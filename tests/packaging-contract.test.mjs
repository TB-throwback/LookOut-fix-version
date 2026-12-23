/**
 * Packaging contract test (scenario P01).
 *
 * Builds the real XPI with the shared build helper (scripts/build-xpi.mjs) into
 * a temporary directory, then asserts the archive layout:
 *   - manifest.json is at the archive root (the build flattens src/),
 *   - every path the manifest declares is actually present,
 *   - the archive exactly matches the allow-list from listPackagedFiles(),
 *   - test/dev-only files (tests/, agents/, node_modules/, package.json, ...)
 *     are excluded.
 *
 * Using the shared helper keeps the test, the build script, and CI from
 * maintaining three copies of the file list. Requires the `fflate` dev
 * dependency to unzip the result.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/packaging-contract.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync } from "fflate";
import { buildXpi, listPackagedFiles } from "../scripts/build-xpi.mjs";

test("P01 packaging contract: layout, declared files, and allow-list", async (t) => {
  const tempDir = await mkdtemp(join(tmpdir(), "lookout-xpi-"));
  t.after(() => rm(tempDir, { recursive: true, force: true }));

  const outputPath = join(tempDir, "lookout_fix_version-beta-tb.xpi");
  buildXpi(outputPath);

  const archive = unzipSync(new Uint8Array(await readFile(outputPath)));
  const names = Object.keys(archive).sort();

  assert.ok(archive["manifest.json"], "manifest.json must be at the archive root");
  assert.equal(names.some((name) => name.startsWith("src/")), false);

  const manifest = JSON.parse(
    new TextDecoder().decode(archive["manifest.json"]),
  );

  // Release guard: the shipped manifest must keep its compatibility cap so the
  // test-only relaxed variant can never leak into a release.
  assert.ok(
    manifest.browser_specific_settings.gecko.strict_max_version,
    "production manifest must declare strict_max_version",
  );

  const declaredPaths = new Set([
    ...Object.values(manifest.icons),
    manifest.background.page,
    manifest.options_ui.page,
    `_locales/${manifest.default_locale}/messages.json`,
  ]);

  for (const api of Object.values(manifest.experiment_apis)) {
    declaredPaths.add(api.schema);
    declaredPaths.add(api.parent.script);
  }

  for (const declaredPath of declaredPaths) {
    assert.ok(
      archive[declaredPath],
      `Missing manifest-declared file: ${declaredPath}`,
    );
  }

  assert.ok(
    archive["message-content-script.js"],
    "Runtime-registered message-content-script.js must be present",
  );
  assert.ok(
    archive["api/LegacyPrefs/README.md"],
    "Currently shipped api/LegacyPrefs/README.md is part of the allow-list",
  );

  assert.deepEqual(names, listPackagedFiles());

  for (const forbiddenPrefix of [
    "tests/",
    "agents/",
    ".github/",
    "node_modules/",
    "WEBEXT-LINTER-CACHE/",
  ]) {
    assert.equal(
      names.some((name) => name.startsWith(forbiddenPrefix)),
      false,
      `Archive must not include ${forbiddenPrefix}`,
    );
  }

  for (const forbiddenFile of [
    "package.json",
    "build.sh",
    "build.bat",
    "scripts/build-xpi.mjs",
  ]) {
    assert.equal(
      names.includes(forbiddenFile),
      false,
      `Archive must not include ${forbiddenFile}`,
    );
  }
});

test("build helper relaxMaxVersion drops only the version cap", async (t) => {
  const tempDir = await mkdtemp(join(tmpdir(), "lookout-xpi-relaxed-"));
  t.after(() => rm(tempDir, { recursive: true, force: true }));

  const plainPath = join(tempDir, "lookout-plain.xpi");
  const relaxedPath = join(tempDir, "lookout-relaxed.xpi");
  buildXpi(plainPath);
  buildXpi(relaxedPath, { relaxMaxVersion: true });

  const readManifest = async (xpiPath) =>
    JSON.parse(
      new TextDecoder().decode(
        unzipSync(new Uint8Array(await readFile(xpiPath)))["manifest.json"],
      ),
    );

  const plain = await readManifest(plainPath);
  const relaxed = await readManifest(relaxedPath);

  assert.ok(plain.browser_specific_settings.gecko.strict_max_version);
  assert.equal(
    relaxed.browser_specific_settings.gecko.strict_max_version,
    undefined,
  );

  // Only the cap may differ; everything else must be byte-for-byte equivalent.
  assert.equal(
    relaxed.browser_specific_settings.gecko.strict_min_version,
    plain.browser_specific_settings.gecko.strict_min_version,
  );
  assert.equal(
    relaxed.browser_specific_settings.gecko.id,
    plain.browser_specific_settings.gecko.id,
  );
  assert.equal(relaxed.version, plain.version);
  assert.deepEqual(relaxed.experiment_apis, plain.experiment_apis);
  assert.deepEqual(Object.keys(relaxed).sort(), Object.keys(plain).sort());
});
