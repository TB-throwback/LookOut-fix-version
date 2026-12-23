#!/usr/bin/env node
/**
 * Thunderbird functional runner (Phase B).
 *
 * Launches a real Thunderbird (under Xvfb), seeds the synthetic messages from
 * `scenarios.mjs` into the profile's Local Folders as an mbox, then opens each
 * message and checks that LookOut decoded the expected attachments into the
 * message's attachment list.
 *
 * No IMAP and no committed binaries: messages are generated at test time by
 * `scenarios.mjs` (TNEF via tests/helpers/tnef-builder.mjs, wrapped by
 * tests/helpers/mime-builder.mjs).
 *
 * Thunderbird must run with a display: the mail services and the 3-pane window
 * do not initialise under `--headless`, so the launch is wrapped in `xvfb-run`.
 * Chrome-scope scripting requires MOZ_REMOTE_ALLOW_SYSTEM_ACCESS=1.
 *
 * Requirements: Linux with tar/xz/bzip2, xvfb + xauth, and a Thunderbird build
 * with `--marionette`. Network access for the download.
 *
 * Exit codes: 0 all scenarios passed, 1 a scenario failed, 2 infra failure.
 */

import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { spawn } from "node:child_process";
import { buildXpi } from "../build-xpi.mjs";
import {
  fetchThunderbird,
  parseArgs,
  readAddonId,
  readAddonState,
  terminateProcess,
  writeProfile,
} from "./run.mjs";
import { MarionetteClient } from "./marionette.mjs";
import { scenarios } from "./scenarios.mjs";

const EXIT_OK = 0;
const EXIT_FAILURE = 1;
const EXIT_INFRA = 2;

// Chrome-scope script: display the message and return the names LookOut has
// placed in the message's live attachment list.
//
// Uses the Thunderbird 115+ object model: the top-level `mail:3pane` window has
// no `gFolderDisplay`/`currentAttachments`; display happens through `about:3pane`
// and attachments live in the nested `about:message` window.
const READ_SCRIPT = `
const done = arguments[arguments.length - 1];
const subject = arguments[0];
const expected = arguments[1] || [];
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
(async () => {
  const { MailServices } = ChromeUtils.importESModule(
    "resource:///modules/MailServices.sys.mjs",
  );

  // Local Folders Inbox. The profile prefs register the account and the runner
  // writes the Inbox mbox before launch, so the folder exists; retry while the
  // store initialises.
  let folder = null;
  for (let i = 0; i < 40 && !folder; i++) {
    try {
      const server = MailServices.accounts.localFoldersServer;
      if (server && server.rootFolder) {
        folder = server.rootFolder.getChildNamed("Inbox");
      }
    } catch (e) {
      // not ready yet
    }
    if (!folder) {
      await sleep(500);
    }
  }
  if (!folder) {
    throw new Error("Local Folders Inbox not found");
  }

  // A seeded mbox has no .msf summary; force a reparse so messages index.
  try {
    folder.updateFolder(null);
  } catch (e) {
    // Indexing catches up on its own.
  }

  const win = Services.wm.getMostRecentWindow("mail:3pane");
  if (!win) {
    throw new Error("no mail:3pane window");
  }
  const tabmail = win.document.getElementById("tabmail");
  const tab = tabmail.tabInfo.find((t) => t.mode && t.mode.name === "mail3PaneTab");
  if (!tab) {
    throw new Error("no mail3PaneTab");
  }
  const about3Pane = tab.chromeBrowser.contentWindow;
  const getAboutMessage = () =>
    tabmail.currentAboutMessage ||
    (about3Pane.messageBrowser && about3Pane.messageBrowser.contentWindow) ||
    null;

  await about3Pane.displayFolder(folder.URI);

  let hdr = null;
  for (let i = 0; i < 40 && !hdr; i++) {
    try {
      hdr = [...folder.messages].find((h) => h.subject === subject);
    } catch (e) {
      // summary not ready
    }
    if (!hdr) {
      await sleep(500);
    }
  }
  if (!hdr) {
    done({ ok: false, message: "message not found: " + subject });
    return;
  }

  await about3Pane.selectMessage(hdr);

  let files = [];
  let attachments = [];
  for (let i = 0; i < 60; i++) {
    const aboutMessage = getAboutMessage();
    if (aboutMessage) {
      attachments = [];
      for (const a of aboutMessage.currentAttachments || []) {
        const record = { name: a.name, contentType: a.contentType };
        // Read the reconstructed message body back, so the runner can assert a
        // rebuilt embedded message is a real message (issue #96), not just that
        // an attachment with that name is present.
        if (a.contentType === "message/rfc822" && a.url) {
          try {
            const raw = await new Promise((resolve, reject) => {
              const channel = Services.io.newChannelFromURI(
                Services.io.newURI(a.url),
                null,
                Services.scriptSecurityManager.getSystemPrincipal(),
                null,
                Ci.nsILoadInfo.SEC_ALLOW_CROSS_ORIGIN_SEC_CONTEXT_IS_NULL,
                Ci.nsIContentPolicy.TYPE_OTHER,
              );
              const loader = Cc["@mozilla.org/network/stream-loader;1"]
                .createInstance(Ci.nsIStreamLoader);
              loader.init({
                onStreamComplete(loader, context, status, resultLength, result) {
                  if (Components.isSuccessCode(status))
                    resolve(Uint8Array.from(result));
                  else
                    reject(new Error("load failed: " + status));
                },
              });
              channel.asyncOpen(loader, null);
            });
            let text = "";
            for (const byte of raw) text += String.fromCharCode(byte);
            record.text = text;
          } catch (e) {
            record.text = "READ_ERROR: " + e;
          }
        }
        attachments.push(record);
      }
      files = attachments.map((a) => a.name);
      if (expected.every((name) => files.includes(name))) {
        break;
      }
    }
    await sleep(500);
  }
  if (!getAboutMessage()) {
    done({ ok: false, message: "about:message window not available" });
    return;
  }
  done({ ok: true, files, attachments });
})().catch((error) => done({ ok: false, message: String(error) }));
`;

// Chrome-scope script: flag a message as junk by setting its spam score, so
// LookOut skips it. The score is a string DB property; `message.junk` is
// derived from it (`junkScore >= threshold`).
const MARK_JUNK_SCRIPT = `
const done = arguments[arguments.length - 1];
const subject = arguments[0];
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
(async () => {
  const { MailServices } = ChromeUtils.importESModule(
    "resource:///modules/MailServices.sys.mjs",
  );
  let folder = null;
  for (let i = 0; i < 40 && !folder; i++) {
    try {
      const server = MailServices.accounts.localFoldersServer;
      if (server && server.rootFolder) {
        folder = server.rootFolder.getChildNamed("Inbox");
      }
    } catch (e) {
      // not ready yet
    }
    if (!folder) {
      await sleep(500);
    }
  }
  if (!folder) {
    throw new Error("Local Folders Inbox not found");
  }
  let hdr = null;
  for (let i = 0; i < 40 && !hdr; i++) {
    try {
      hdr = [...folder.messages].find((h) => h.subject === subject);
    } catch (e) {
      // summary not ready
    }
    if (!hdr) {
      await sleep(500);
    }
  }
  if (!hdr) {
    throw new Error("message not found: " + subject);
  }
  hdr.setStringProperty("junkscore", "100");
  hdr.setStringProperty("junkscoreorigin", "test");
  done({ ok: true });
})().catch((error) => done({ ok: false, message: String(error) }));
`;

// Serialise generated messages as a single mbox file (LF line endings, a
// "From " envelope line per message). Keeps Local Folders from needing an
// account-setup step; bodies must not contain "From " lines.
export function toMbox(messages) {
  return messages
    .map((message) => {
      const body = message.replace(/\r\n/g, "\n");
      return `From sender@example.com Thu Jan 01 00:00:00 2025\n${body}\n`;
    })
    .join("");
}

function parseFunctionalArgs(argv) {
  let marionettePort = 2828;
  const rest = [];
  for (let i = 0; i < argv.length; i++) {
    if (argv[i] === "--marionette-port") {
      marionettePort = Number(argv[++i]);
    } else {
      rest.push(argv[i]);
    }
  }
  const args = parseArgs(rest);
  args.marionettePort = marionettePort;
  return args;
}

function sleep(ms) {
  return new Promise((resolvePromise) => setTimeout(resolvePromise, ms));
}

async function connectMarionette(port, timeoutMs) {
  const deadline = Date.now() + timeoutMs;
  let lastError;
  while (Date.now() < deadline) {
    const client = new MarionetteClient({ port, timeoutMs: 120000 });
    try {
      await client.connect();
      return client;
    } catch (error) {
      lastError = error;
      client.close();
      await sleep(2000);
    }
  }
  throw new Error(`Marionette never became available: ${lastError}`);
}

async function main() {
  const args = parseFunctionalArgs(process.argv.slice(2));
  if (args.help) {
    console.log(`Usage: node scripts/tb-compat/functional.mjs [options]

Loads the extension into a real Thunderbird, seeds the synthetic scenarios from
scripts/tb-compat/scenarios.mjs into Local Folders, and checks LookOut decoded
the expected attachments.

Options:
  --channel <stable|beta|esr>  Release channel to download (default stable)
  --version <version>          Explicit version from archive.mozilla.org
  --binary <path>              Use an existing Thunderbird binary
  --relax-max-version          Build the XPI with strict_max_version removed
  --timeout <seconds>          How long to wait for load (default 120)
  --marionette-port <port>     Marionette port (default 2828)
  --keep                       Keep the temp dir and profile for debugging
  --no-xvfb                    Do not wrap the launch in xvfb-run
  -h, --help                   Show this help`);
    return EXIT_OK;
  }

  const addonId = args.addonId ?? readAddonId();
  const workDir = mkdtempSync(join(tmpdir(), "lookout-tb-functional-"));
  console.log(`[tb-functional] addon=${addonId} workdir=${workDir}`);

  const allScenarios = scenarios();
  let proc = null;
  let client = null;
  let tbOutput = "";
  let result = EXIT_INFRA;

  try {
    const xpiPath = join(workDir, "lookout.xpi");
    buildXpi(xpiPath, { relaxMaxVersion: args.relaxMaxVersion });

    const { binary, version, source } = await fetchThunderbird(args, workDir);
    console.log(`[tb-functional] thunderbird ${version} (${source})`);

    const profileDir = join(workDir, "profile");
    writeProfile(profileDir, {
      installDir: dirname(binary),
      xpiPath,
      addonId,
      manageInstallDir: !args.binary,
    });

    // Pre-seed Local Folders Inbox as an mbox (this also creates the folder;
    // a fresh Local Folders account has none).
    const localFolders = join(profileDir, "Mail", "Local Folders");
    mkdirSync(localFolders, { recursive: true });
    writeFileSync(join(localFolders, "Inbox"), toMbox(allScenarios.map((s) => s.message)));
    console.log(`[tb-functional] seeded ${allScenarios.length} messages into Local Folders/Inbox`);

    const launchArgs = ["--profile", profileDir, "--no-remote", "--marionette"];
    const command = args.useXvfb ? "xvfb-run" : binary;
    const commandArgs = args.useXvfb ? ["--auto-servernum", binary, ...launchArgs] : launchArgs;
    console.log(`[tb-functional] launching: ${command} ${commandArgs.join(" ")}`);

    proc = spawn(command, commandArgs, {
      env: { ...process.env, MOZ_REMOTE_ALLOW_SYSTEM_ACCESS: "1" },
      stdio: ["ignore", "pipe", "pipe"],
      detached: true,
    });
    proc.stdout.on("data", (chunk) => {
      tbOutput += chunk;
      process.stdout.write(chunk);
    });
    proc.stderr.on("data", (chunk) => {
      tbOutput += chunk;
      process.stderr.write(chunk);
    });

    client = await connectMarionette(args.marionettePort, args.timeout * 1000);
    await client.newSession();
    await client.setContext("chrome");
    console.log("[tb-functional] Marionette connected");

    // Wait until the addon is loaded before reading attachment lists.
    const deadline = Date.now() + args.timeout * 1000;
    let state = { status: "missing" };
    while (Date.now() < deadline) {
      state = readAddonState(profileDir, addonId);
      if (state.status === "enabled") break;
      await sleep(2000);
    }
    if (state.status !== "enabled") {
      console.error(`[tb-functional] addon not enabled: ${state.status}`);
      result = EXIT_FAILURE;
      return;
    }

    let failures = 0;
    for (const scenario of allScenarios) {
      if (scenario.junk) {
        const marked = await client.executeScript(
          MARK_JUNK_SCRIPT,
          [scenario.subject],
          { async: true },
        );
        if (!marked?.ok) {
          console.error(`  [${scenario.name}] junk-mark failed: ${marked?.message}`);
          failures++;
          continue;
        }
      }

      const observed = await client.executeScript(
        READ_SCRIPT,
        [scenario.subject, scenario.expectFiles],
        { async: true },
      );
      if (!observed?.ok) {
        console.error(`  [${scenario.name}] read failed: ${observed?.message}`);
        failures++;
        continue;
      }
      const expected = scenario.expectFiles;
      const actual = observed.files ?? [];
      const missing = expected.filter((name) => !actual.includes(name));
      const unexpected = actual.filter((name) => !expected.includes(name));
      if (missing.length === 0 && unexpected.length === 0) {
        console.log(`  [${scenario.name}] OK (${actual.join(", ")})`);
      } else {
        console.error(
          `  [${scenario.name}] FAIL expected [${expected.join(", ")}]; saw [${actual.join(", ")}]`,
        );
        failures++;
      }

      // Optional per-attachment MIME type assertions (issues #111, #96).
      for (const [name, type] of Object.entries(scenario.expectTypes ?? {})) {
        const found = (observed.attachments ?? []).find((a) => a.name === name);
        if (!found) {
          console.error(
            `  [${scenario.name}] FAIL no attachment named ${name} for type check`,
          );
          failures++;
        } else if (found.contentType !== type) {
          console.error(
            `  [${scenario.name}] FAIL ${name} contentType expected ${type}; saw ${found.contentType}`,
          );
          failures++;
        }
      }

      // Optional content assertions against a rebuilt .eml (issue #96).
      for (const needle of scenario.expectEmlContains ?? []) {
        const hit = (observed.attachments ?? []).some(
          (a) => typeof a.text === "string" && a.text.includes(needle),
        );
        if (!hit) {
          const seen = (observed.attachments ?? [])
            .map((a) => `${a.name}:${(a.text ?? "").slice(0, 60)}`)
            .join(" | ");
          console.error(
            `  [${scenario.name}] FAIL .eml does not contain ${JSON.stringify(needle)} (${seen})`,
          );
          failures++;
        }
      }
    }

    result = failures === 0 ? EXIT_OK : EXIT_FAILURE;
    console.log(`[tb-functional] ${allScenarios.length - failures}/${allScenarios.length} scenarios passed`);
  } catch (error) {
    console.error(`[tb-functional] infra failure: ${error.stack ?? error}`);
    result = EXIT_INFRA;
  } finally {
    if (args.log) {
      writeFileSync(args.log, tbOutput);
    }
    if (client) {
      await client.quit().catch(() => {});
      client.close();
    }
    await terminateProcess(proc);
    if (args.keep) {
      console.log(`[tb-functional] kept ${workDir}`);
    } else {
      rmSync(workDir, { recursive: true, force: true });
    }
  }

  process.exitCode = result;
}

export { parseFunctionalArgs };

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main();
}
