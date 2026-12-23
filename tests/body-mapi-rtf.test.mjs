import test from "node:test";
import assert from "node:assert/strict";
import {
  buildMapi,
  buildTnef,
  LVL_MESSAGE,
  MAPI_PROP,
  mapiMultiStringProperty,
  mapiStringProperty,
  textBodyAttribute,
  TNEF_ATTR,
  TNEF_TYPE,
  tnefAttribute,
} from "./helpers/tnef-builder.mjs";
import { parseTnef } from "./helpers/parser-loader.mjs";

test("B01 text body respects default and custom body_part_prefix", async () => {
  const input = buildTnef([textBodyAttribute("Hello body")]);

  for (const [prefix, expectedName] of [
    ["body_part_", "body_part_0.txt"],
    ["note_", "note_0.txt"],
  ]) {
    const records = await parseTnef(input, { body_part_prefix: prefix });

    assert.equal(records.length, 1);
    assert.equal(records[0].filename, expectedName);
    assert.equal(records[0].contentType, "text/plain");
    assert.equal(Buffer.from(records[0].bytes).toString(), "Hello body");
  }
});

test("B02 MAPI HTML body emits one part per value", async () => {
  const input = buildTnef([
    tnefAttribute(
      LVL_MESSAGE,
      TNEF_ATTR.MAPI_PROPS,
      TNEF_TYPE.BYTE,
      buildMapi([
        mapiMultiStringProperty(
          MAPI_PROP.BODY_HTML,
          ["<p>One</p>", "<p>Two</p>"],
          { unicode: true },
        ),
      ]),
    ),
  ]);

  const records = await parseTnef(input);

  assert.deepEqual(
    records.map((record) => record.filename),
    ["body_part_0.html", "body_part_1.html"],
  );
  assert.deepEqual(
    records.map((record) => record.contentType),
    ["text/html", "text/html"],
  );
  assert.deepEqual(
    records.map((record) => Buffer.from(record.bytes).toString()),
    ["<p>One</p>", "<p>Two</p>"],
  );
});

test("B03 raw MAPI output follows attach_raw_mapi", async () => {
  const input = buildTnef([
    tnefAttribute(
      LVL_MESSAGE,
      TNEF_ATTR.MAPI_PROPS,
      TNEF_TYPE.BYTE,
      buildMapi([mapiStringProperty(MAPI_PROP.SUBJECT, "Hello")]),
    ),
  ]);

  const disabled = await parseTnef(input, { attach_raw_mapi: false });
  assert.deepEqual(disabled, []);

  const enabled = await parseTnef(input, { attach_raw_mapi: true });
  assert.equal(enabled.length, 1);
  assert.equal(enabled[0].filename, "body_part_0.txt");
  assert.equal(enabled[0].contentType, "text/plain");
  assert.equal(
    Buffer.from(enabled[0].bytes).toString(),
    "SUBJECT: type=STRING; value='Hello'\n",
  );
});
