/**
 * Unit tests for the Thunderbird compat runner's pure helpers.
 *
 * The runner itself (scripts/tb-compat/run.mjs) downloads and launches a real
 * Thunderbird, which cannot run in the normal unit suite. These tests cover the
 * argument parsing and the `extensions.json` state reader so a regression in
 * either is caught without Thunderbird. The harness is exercised for real in
 * .github/workflows/tb-compat.yml.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/tb-compat-runner.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { parseArgs, readAddonState } from "../scripts/tb-compat/run.mjs";
import { parseFunctionalArgs, toMbox } from "../scripts/tb-compat/functional.mjs";

test("parseArgs applies defaults", () => {
  const args = parseArgs([]);
  assert.equal(args.channel, "stable");
  assert.equal(args.version, null);
  assert.equal(args.xpi, null);
  assert.equal(args.relaxMaxVersion, false);
  assert.equal(args.keep, false);
  assert.equal(args.timeout, 120);
  assert.equal(args.headless, true);
  assert.equal(args.useXvfb, true);
});

test("parseArgs reads flags and values", () => {
  const args = parseArgs([
    "--channel", "beta",
    "--relax-max-version",
    "--timeout", "30",
    "--keep",
    "--no-headless",
    "--no-xvfb",
    "--xpi", "/tmp/lookout.xpi",
    "--addon-id", "custom@id",
  ]);
  assert.equal(args.channel, "beta");
  assert.equal(args.relaxMaxVersion, true);
  assert.equal(args.timeout, 30);
  assert.equal(args.keep, true);
  assert.equal(args.headless, false);
  assert.equal(args.useXvfb, false);
  assert.equal(args.xpi, "/tmp/lookout.xpi");
  assert.equal(args.addonId, "custom@id");
});

test("parseArgs rejects unknown arguments", () => {
  assert.throws(() => parseArgs(["--nope"]), /Unknown argument/);
});

test("readAddonState reports enabled, disabled, pending, absent, missing and unparseable", async (t) => {
  const dir = await mkdtemp(join(tmpdir(), "tb-compat-state-"));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const id = "lookout@s3_fix_version";
  const path = join(dir, "extensions.json");

  // missing
  assert.deepEqual(readAddonState(dir, id), { status: "missing" });

  // enabled
  await writeFile(
    path,
    JSON.stringify({ addons: [{ id, active: true, appDisabled: false, userDisabled: false }] }),
  );
  assert.equal(readAddonState(dir, id).status, "enabled");

  // appDisabled (version cap) -> disabled
  await writeFile(
    path,
    JSON.stringify({ addons: [{ id, active: false, appDisabled: true, userDisabled: false }] }),
  );
  assert.equal(readAddonState(dir, id).status, "disabled");

  // present but not yet active -> pending (keep waiting)
  await writeFile(
    path,
    JSON.stringify({ addons: [{ id, active: false, appDisabled: false, userDisabled: false }] }),
  );
  assert.equal(readAddonState(dir, id).status, "pending");

  // absent
  await writeFile(path, JSON.stringify({ addons: [{ id: "other@id", active: true }] }));
  assert.equal(readAddonState(dir, id).status, "absent");

  // unparseable
  await writeFile(path, "not json");
  assert.equal(readAddonState(dir, id).status, "unparseable");
});

test("parseFunctionalArgs handles --marionette-port without tripping parseArgs", () => {
  const defaults = parseFunctionalArgs([]);
  assert.equal(defaults.marionettePort, 2828);

  const args = parseFunctionalArgs([
    "--channel", "beta",
    "--marionette-port", "2900",
    "--relax-max-version",
  ]);
  assert.equal(args.channel, "beta");
  assert.equal(args.marionettePort, 2900);
  assert.equal(args.relaxMaxVersion, true);
});

test("toMbox normalises line endings and adds a From envelope per message", () => {
  const single = toMbox(["Subject: A\r\n\r\nbody"]);
  assert.equal(single.includes("\r"), false);
  assert.equal(
    single,
    "From sender@example.com Thu Jan 01 00:00:00 2025\nSubject: A\n\nbody\n",
  );

  const two = toMbox(["a", "b"]);
  assert.equal((two.match(/^From /gm) || []).length, 2);
});
