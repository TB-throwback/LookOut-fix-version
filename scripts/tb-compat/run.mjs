#!/usr/bin/env node
/**
 * Thunderbird load/compat runner (Phase A).
 *
 * Downloads a real Thunderbird build for a release channel, installs the
 * LookOut XPI into a throwaway profile, launches Thunderbird headless, and
 * verifies the extension actually loads and stays enabled. This is the only
 * check that exercises Thunderbird itself; the Node suite covers the parser.
 *
 * Why both the production and a relaxed XPI exist:
 *   - Production XPI keeps `strict_max_version`; on a newer build the addon is
 *     `appDisabled` purely from that cap. That is the "bump the cap" signal.
 *   - `--relax-max-version` builds an XPI with the cap removed, so the same
 *     run on the newest build proves the code and Experiment APIs still work.
 *
 * Requirements: Linux with `tar` (and `xz`/`bzip2`), plus `xvfb-run` unless
 * `--no-xvfb` is passed. Network access to download.mozilla.org /
 * archive.mozilla.org.
 *
 * Exit codes:
 *   0  extension loaded and is enabled
 *   1  extension failed to load / was disabled (a real compatibility failure)
 *   2  infrastructure failure (download, extraction, launch setup)
 */

import {
  existsSync,
  mkdtempSync,
  mkdirSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from "node:fs";
import { tmpdir } from "node:os";
import { dirname, join, resolve } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { spawn, spawnSync } from "node:child_process";
import { buildXpi, DEFAULT_OUTPUT } from "../build-xpi.mjs";

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..", "..");
const SRC_DIR = join(REPO_ROOT, "src");

const CHANNEL_URLS = {
  stable: "https://download.mozilla.org/?product=thunderbird-latest&os=linux64&lang=en-US",
  beta: "https://download.mozilla.org/?product=thunderbird-beta-latest&os=linux64&lang=en-US",
  esr: "https://download.mozilla.org/?product=thunderbird-esr-latest&os=linux64&lang=en-US",
};

const EXIT_OK = 0;
const EXIT_LOAD_FAILURE = 1;
const EXIT_INFRA = 2;

function parseArgs(argv) {
  const args = {
    channel: "stable",
    version: null,
    xpi: null,
    relaxMaxVersion: false,
    keep: false,
    timeout: 120,
    headless: true,
    useXvfb: true,
    addonId: null,
    binary: null,
    log: null,
  };
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    const next = () => argv[++i];
    switch (arg) {
      case "--channel": args.channel = next(); break;
      case "--version": args.version = next(); break;
      case "--xpi": args.xpi = next(); break;
      case "--addon-id": args.addonId = next(); break;
      case "--binary": args.binary = next(); break;
      case "--timeout": args.timeout = Number(next()); break;
      case "--log": args.log = next(); break;
      case "--relax-max-version": args.relaxMaxVersion = true; break;
      case "--keep": args.keep = true; break;
      case "--no-headless": args.headless = false; break;
      case "--no-xvfb": args.useXvfb = false; break;
      case "-h":
      case "--help": args.help = true; break;
      default:
        throw new Error(`Unknown argument: ${arg}`);
    }
  }
  return args;
}

function usage() {
  console.log(`Usage: node scripts/tb-compat/run.mjs [options]

Options:
  --channel <stable|beta|esr>  Release channel to download (default stable)
  --version <version>          Explicit version from archive.mozilla.org
  --xpi <path>                 XPI to install (default: freshly built)
  --relax-max-version          Build an XPI with strict_max_version removed
  --addon-id <id>              Add-on id to look for (default from manifest)
  --binary <path>              Use an existing Thunderbird binary
  --timeout <seconds>          How long to wait for load (default 120)
  --log <path>                 Also write the captured Thunderbird output here
  --keep                       Keep the temp dir and profile for debugging
  --no-headless                Run with a visible window (needs a display)
  --no-xvfb                    Do not wrap the launch in xvfb-run
  -h, --help                   Show this help
`);
}

function readAddonId() {
  const manifest = JSON.parse(readFileSync(join(SRC_DIR, "manifest.json"), "utf8"));
  return manifest.browser_specific_settings.gecko.id;
}

function archiveUrl(version) {
  const base = `https://archive.mozilla.org/pub/thunderbird/releases/${version}/linux-x86_64/en-US`;
  return [`${base}/thunderbird-${version}.tar.xz`, `${base}/thunderbird-${version}.tar.bz2`];
}

async function download(url, dest) {
  const response = await fetch(url, { redirect: "follow" });
  if (!response.ok) {
    throw new Error(`HTTP ${response.status} for ${url}`);
  }
  writeFileSync(dest, Buffer.from(await response.arrayBuffer()));
  return response.url;
}

async function fetchThunderbird(args, workDir) {
  if (args.binary) {
    return { binary: args.binary, version: args.version ?? "local", source: "local" };
  }

  const urls = args.version ? archiveUrl(args.version) : [CHANNEL_URLS[args.channel]];
  if (urls.some((url) => url === undefined)) {
    throw new Error(`Unknown channel: ${args.channel}`);
  }

  let lastError;
  for (const url of urls) {
    const ext = url.endsWith(".tar.bz2") ? "tar.bz2" : "tar.xz";
    const archivePath = join(workDir, `thunderbird.${ext}`);
    try {
      const finalUrl = await download(url, archivePath);
      const extractDir = join(workDir, "tb");
      mkdirSync(extractDir, { recursive: true });
      const tar = spawnSync("tar", ["-xf", archivePath, "-C", extractDir], {
        stdio: "inherit",
      });
      if (tar.status !== 0) {
        throw new Error(`tar exited with ${tar.status}`);
      }
      const version = (finalUrl.match(/thunderbird-([0-9][^/]*?)\.tar\.(xz|bz2)$/) ?? [])[1] ?? args.channel;
      return {
        binary: join(extractDir, "thunderbird", "thunderbird"),
        version,
        source: finalUrl,
      };
    } catch (error) {
      lastError = error;
    }
  }
  throw new Error(`Could not fetch Thunderbird: ${lastError}`);
}

function writeProfile(profileDir, { installDir, xpiPath, addonId, manageInstallDir = true }) {
  mkdirSync(profileDir, { recursive: true });
  const userJs = readFileSync(join(REPO_ROOT, "scripts", "tb-compat", "user.js"), "utf8");
  writeFileSync(join(profileDir, "user.js"), userJs);

  // Force-install via enterprise policy (forward-compatible; no signature pref)
  // and keep a sideloaded copy in the profile as a fallback. Only write the
  // policy when we own the installation directory (a downloaded build); never
  // mutate a user-supplied `--binary` install.
  if (manageInstallDir && installDir) {
    const distributionDir = join(installDir, "distribution");
    mkdirSync(distributionDir, { recursive: true });
    const policies = {
      policies: {
        ExtensionSettings: {
          [addonId]: {
            installation_mode: "force_installed",
            install_url: pathToFileURL(xpiPath).href,
          },
        },
      },
    };
    writeFileSync(join(distributionDir, "policies.json"), JSON.stringify(policies, null, 2));
  }

  const extensionsDir = join(profileDir, "extensions");
  mkdirSync(extensionsDir, { recursive: true });
  writeFileSync(join(extensionsDir, `${addonId}.xpi`), readFileSync(xpiPath));
}

function readAddonState(profileDir, addonId) {
  const path = join(profileDir, "extensions.json");
  if (!existsSync(path)) {
    return { status: "missing" };
  }
  let data;
  try {
    data = JSON.parse(readFileSync(path, "utf8"));
  } catch (error) {
    return { status: "unparseable", message: String(error) };
  }
  const addon = (data.addons ?? []).find((item) => item.id === addonId);
  if (!addon) {
    return { status: "absent" };
  }
  if (addon.active === true && addon.appDisabled === false && addon.userDisabled === false) {
    return { status: "enabled", addon };
  }
  // Terminally disabled (compatibility cap or user action): a restart will not
  // change this, so there is no point waiting for it.
  if (addon.appDisabled === true || addon.userDisabled === true) {
    return { status: "disabled", addon };
  }
  // Present but not active yet (still starting up).
  return { status: "pending", addon };
}

function sleep(ms) {
  return new Promise((resolvePromise) => setTimeout(resolvePromise, ms));
}

async function waitForLoad(profileDir, addonId, { timeoutMs, logPath, proc }) {
  const deadline = Date.now() + timeoutMs;
  let last = { status: "missing" };
  while (Date.now() < deadline) {
    last = readAddonState(profileDir, addonId);
    // `enabled` and `disabled` are terminal; keep waiting only while the add-on
    // is not present yet (missing/absent/pending).
    if (last.status === "enabled" || last.status === "disabled") {
      return last;
    }
    if (proc.exitCode !== null) {
      break; // Thunderbird exited before we saw a state
    }
    await sleep(2000);
  }
  return last;
}

function tail(path, lines = 60) {
  if (!existsSync(path)) {
    return "";
  }
  const content = readFileSync(path, "utf8").split("\n");
  return content.slice(-lines).join("\n");
}

// Terminate a (possibly wrapped) launch and release its stdio pipes.
//
// Spawns use `detached: true` so the whole process group can be killed; killing
// only the direct child (e.g. `xvfb-run`) leaves Thunderbird alive, which keeps
// the piped stdout/stderr open and hangs the run.
export async function terminateProcess(proc, { graceMs = 1000 } = {}) {
  if (!proc) {
    return;
  }
  const signal = (sig) => {
    try {
      process.kill(-proc.pid, sig); // whole process group
    } catch {
      try {
        proc.kill(sig);
      } catch {
        // already gone
      }
    }
  };

  if (proc.exitCode === null && proc.signalCode === null) {
    signal("SIGTERM");
    await new Promise((resolvePromise) => setTimeout(resolvePromise, graceMs));
    if (proc.exitCode === null && proc.signalCode === null) {
      signal("SIGKILL");
    }
  }

  proc.stdout?.destroy();
  proc.stderr?.destroy();
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args.help) {
    usage();
    return EXIT_OK;
  }

  const addonId = args.addonId ?? readAddonId();
  const workDir = mkdtempSync(join(tmpdir(), "lookout-tb-compat-"));
  console.log(`[tb-compat] channel=${args.channel} addon=${addonId} workdir=${workDir}`);

  let proc = null;
  let stdout = "";
  let result = EXIT_INFRA;
  try {
    let xpiPath = args.xpi;
    if (!xpiPath) {
      xpiPath = join(workDir, "lookout.xpi");
      buildXpi(xpiPath, { relaxMaxVersion: args.relaxMaxVersion });
    }
    console.log(`[tb-compat] xpi=${xpiPath} relaxMaxVersion=${args.relaxMaxVersion}`);

    const { binary, version, source } = await fetchThunderbird(args, workDir);
    console.log(`[tb-compat] thunderbird ${version} (${source}) -> ${binary}`);

    const profileDir = join(workDir, "profile");
    writeProfile(profileDir, {
      installDir: dirname(binary),
      xpiPath,
      addonId,
      manageInstallDir: !args.binary,
    });

    const logPath = join(workDir, "thunderbird.log");
    const launchArgs = ["--profile", profileDir, "--no-remote"];
    if (args.headless) {
      launchArgs.push("--headless");
    }

    // Headless Thunderbird needs no display; wrapping it in xvfb-run is both
    // pointless and hard to terminate cleanly.
    const useXvfb = args.useXvfb && !args.headless;
    const command = useXvfb ? "xvfb-run" : binary;
    const commandArgs = useXvfb ? ["--auto-servernum", binary, ...launchArgs] : launchArgs;
    console.log(`[tb-compat] launching: ${command} ${commandArgs.join(" ")}`);

    proc = spawn(command, commandArgs, {
      env: { ...process.env, MOZ_HEADLESS: args.headless ? "1" : process.env.MOZ_HEADLESS },
      stdio: ["ignore", "pipe", "pipe"],
      detached: true,
    });
    proc.stdout.on("data", (chunk) => { stdout += chunk; });
    proc.stderr.on("data", (chunk) => { stdout += chunk; });
    proc.on("error", (error) => { stdout += `spawn error: ${error}\n`; });

    const state = await waitForLoad(profileDir, addonId, {
      timeoutMs: args.timeout * 1000,
      logPath,
      proc,
    });
    writeFileSync(logPath, stdout);

    if (state.status === "enabled") {
      console.log(`[tb-compat] OK: ${addonId} loaded on Thunderbird ${version}`);
      result = EXIT_OK;
    } else {
      console.error(`[tb-compat] FAIL: addon state = ${state.status}`);
      if (state.message) {
        console.error(`[tb-compat] ${state.message}`);
      }
      console.error(`--- thunderbird log (tail) ---\n${tail(logPath)}`);
      result = state.status === "missing" || state.status === "unparseable" ? EXIT_INFRA : EXIT_LOAD_FAILURE;
    }
  } catch (error) {
    console.error(`[tb-compat] infra failure: ${error.stack ?? error}`);
    result = EXIT_INFRA;
  } finally {
    if (args.log) {
      writeFileSync(args.log, stdout);
    }
    await terminateProcess(proc);
    if (args.keep) {
      console.log(`[tb-compat] kept ${workDir}`);
    } else {
      rmSync(workDir, { recursive: true, force: true });
    }
  }

  process.exitCode = result;
}

export {
  parseArgs,
  readAddonState,
  CHANNEL_URLS,
  readAddonId,
  fetchThunderbird,
  writeProfile,
};

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  main();
}
