/**
 * Unit tests for the Phase B integration scenarios.
 *
 * The functional runner needs a live Thunderbird, but the scenario definitions
 * do not: each generated message's TNEF payload is decoded through the
 * production parser and compared against the scenario's declared expectation.
 * That keeps `expectFiles` honest without Thunderbird.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/tb-compat-scenarios.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { scenarios } from "../scripts/tb-compat/scenarios.mjs";
import { extractBase64Part } from "./helpers/mime-builder.mjs";
import { parseTnef } from "./helpers/parser-loader.mjs";
import {
  isJunkMessage,
  partitionDecodedFiles,
} from "../src/scripts/message-logic.mjs";

for (const scenario of scenarios()) {
  test(`scenario ${scenario.name}: parser and extension expectations agree`, async () => {
    assert.match(scenario.message, /filename="winmail\.dat"/);

    const payload = Buffer.from(
      extractBase64Part(scenario.message, "winmail.dat"),
      "base64",
    );
    const records = await parseTnef(new Uint8Array(payload));

    // What the parser produces.
    assert.deepEqual(
      records.map((record) => record.filename),
      scenario.parserFiles,
    );

    // Optional MIME type expectations (issues #111, #96) are asserted on the
    // parser output here and on Thunderbird's live attachments by the runner.
    for (const [name, type] of Object.entries(scenario.expectTypes ?? {})) {
      const record = records.find((r) => r.filename === name);
      assert.ok(record, `parser did not produce ${name}`);
      assert.equal(record.contentType, type, `${name} contentType`);
    }

    // Junk messages are short-circuited before partitioning: nothing is
    // decoded, so only the original winmail.dat remains.
    if (scenario.junk) {
      assert.equal(isJunkMessage({ junk: true }), true);
      assert.deepEqual(scenario.expectFiles, ["winmail.dat"]);
      assert.equal(
        scenario.expectFiles.includes(scenario.parserFiles[0]),
        false,
      );
      return;
    }

    // What the extension's planning logic turns into attachments, with the
    // default prefs (replace_body on). This is what the functional runner
    // asserts end-to-end.
    const partition = partitionDecodedFiles(
      records.map((record) => ({
        name: record.filename,
        type: record.contentType,
        size: record.length,
      })),
      { partNamePrefix: "1", replaceBody: true },
    );
    assert.deepEqual(
      partition.attachments.map((attachment) => attachment.name),
      scenario.expectFiles,
    );
  });
}
