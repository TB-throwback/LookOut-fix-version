/**
 * Body, MAPI, and RTF tests (scenarios B01-B07).
 *
 * Covers text / HTML body parts, the raw-MAPI dump mode, MAPI property
 * decoding (scalars, strings, binary, multi-value, GUID-prefixed / named
 * properties, name and id fallbacks), and RTF decompression.
 *
 * Two seams are exercised here:
 *   - End-to-end: buildMapi() / mapiPropsAttribute() wrap properties in a TNEF
 *     stream that parseTnef() decodes into body-part files.
 *   - Direct: readMapiProperties() calls the exported parser.mapi_attr_read()
 *     on a raw MAPI buffer, and B07 calls parser.rtf_data_parse() directly.
 *     Prefer the direct seam when asserting byte-level decoding, and the
 *     end-to-end seam when asserting which files are emitted.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/body-mapi-rtf.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import {
  buildMapi,
  buildTnef,
  LVL_MESSAGE,
  MAPI_PROP,
  MAPI_TYPE,
  mapiBinaryProperty,
  mapiMultiStringProperty,
  mapiNamedScalarProperty,
  mapiPropsAttribute,
  mapiScalarProperty,
  mapiStringProperty,
  messageClassAttribute,
  rtfCompressedData,
  rtfUncompressedData,
  textBodyAttribute,
  TNEF_ATTR,
  TNEF_TYPE,
  tnefAttribute,
} from "./helpers/tnef-builder.mjs";
import {
  binaryToBytes,
  bytesToBinary,
  loadParser,
  parseTnef,
} from "./helpers/parser-loader.mjs";

// Reads raw MAPI properties straight through the exported parser function,
// bypassing the TNEF container. Used to assert byte-level decoding.
async function readMapiProperties(properties) {
  const parser = await loadParser();
  const mapi = buildMapi(properties);
  return parser.mapi_attr_read(bytesToBinary(mapi), mapi.length);
}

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
  // Raw mode dumps each property as "<NAME>: type=<TYPE>; value='<v>'".
  assert.equal(
    Buffer.from(enabled[0].bytes).toString(),
    "SUBJECT: type=STRING; value='Hello'\n",
  );
});

test("B04 MAPI scalar properties decode and format correctly", async () => {
  const systimeDate = new Date(Date.UTC(2025, 0, 2, 3, 4, 5));
  const guidValue = {
    data1: 0x01020304,
    data2: 0x0506,
    data3: 0x0708,
    data4: [9, 10, 11, 12, 13, 14, 15, 16],
  };

  const decoded = await readMapiProperties([
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.SHORT, 0x1234),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.INT, 123456),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.BOOLEAN, 1),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.INT64, 0x0102030405n),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.FLOAT, 1.5),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.DOUBLE, 2.25),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.SYSTIME, systimeDate),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.NULL),
    mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.CLSID, guidValue),
  ]);

  assert.equal(decoded.length, 10);
  const [short, int, boolean, int64, float, double, systime, nullProp, clsid] =
    decoded;

  assert.equal(short.type, MAPI_TYPE.SHORT);
  assert.equal(short.values[0], 0x1234);
  assert.equal(int.type, MAPI_TYPE.INT);
  assert.equal(int.values[0], 123456);
  assert.equal(boolean.type, MAPI_TYPE.BOOLEAN);
  assert.equal(boolean.values[0], 1);
  assert.equal(int64.type, MAPI_TYPE.INT64);
  assert.equal(int64.values[0], Number(0x0102030405n));
  assert.equal(float.type, MAPI_TYPE.FLOAT);
  assert.equal(float.values[0], 1.5);
  assert.equal(double.type, MAPI_TYPE.DOUBLE);
  assert.equal(double.values[0], 2.25);
  assert.equal(systime.type, MAPI_TYPE.SYSTIME);
  assert.equal(systime.values[0].getTime(), systimeDate.getTime());
  assert.equal(nullProp.type, MAPI_TYPE.NULL);
  assert.equal(nullProp.num_values, 0);
  assert.equal(nullProp.values, null);
  assert.equal(clsid.type, MAPI_TYPE.CLSID);
  assert.equal(clsid.values[0].data1, guidValue.data1);
  assert.equal(clsid.values[0].data2, guidValue.data2);
  assert.equal(clsid.values[0].data3, guidValue.data3);
  assert.deepEqual(Array.from(clsid.values[0].data4), guidValue.data4);

  const records = await parseTnef(
    buildTnef([
      mapiPropsAttribute([
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.SHORT, 0x1234),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.INT, 123456),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.BOOLEAN, 1),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.INT64, 0x0102030405n),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.FLOAT, 1.5),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.DOUBLE, 2.25),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.NULL),
        mapiScalarProperty(MAPI_PROP.SUBJECT, MAPI_TYPE.CLSID, guidValue),
      ]),
    ]),
    { attach_raw_mapi: true },
  );

  assert.equal(records.length, 1);
  // INT64 renders as zero-padded hex; CLSID as a canonical GUID string; NULL
  // prints "value=null" with no value array.
  assert.equal(
    Buffer.from(records[0].bytes).toString(),
    [
      "SUBJECT: type=SHORT; value='4660'",
      "SUBJECT: type=INT; value='123456'",
      "SUBJECT: type=BOOLEAN; value='1'",
      "SUBJECT: type=INT64; value=0000000102030405",
      "SUBJECT: type=FLOAT; value='1.5'",
      "SUBJECT: type=DOUBLE; value='2.25'",
      "SUBJECT: type=NULL; value=null",
      "SUBJECT: type=CLSID; value=01020304-0506-0708-090a-0b0c0d0e0f10",
      "",
    ].join("\n"),
  );
});

test("B05 MAPI strings, binary values, and multi-value counts survive decoding", async () => {
  const [stringProp] = await readMapiProperties([
    mapiStringProperty(MAPI_PROP.SUBJECT, "Hello"),
  ]);
  assert.equal(stringProp.type, MAPI_TYPE.STRING);
  assert.equal(stringProp.num_values, 1);
  assert.deepEqual(stringProp.values, ["Hello"]);

  const [unicodeProp] = await readMapiProperties([
    mapiStringProperty(MAPI_PROP.SUBJECT, "café 日本", { unicode: true }),
  ]);
  assert.equal(unicodeProp.type, MAPI_TYPE.UNICODE_STRING);
  assert.equal(unicodeProp.num_values, 1);
  assert.deepEqual(unicodeProp.values, ["café 日本"]);

  const binaryValue = [0, 1, 2, 253, 254, 255];
  const [binaryProp] = await readMapiProperties([
    mapiBinaryProperty(MAPI_PROP.SUBJECT, binaryValue),
  ]);
  assert.equal(binaryProp.type, MAPI_TYPE.BINARY);
  assert.equal(binaryProp.num_values, 1);
  assert.deepEqual([...binaryToBytes(binaryProp.values[0])], binaryValue);

  const [multiProp] = await readMapiProperties([
    mapiMultiStringProperty(MAPI_PROP.SUBJECT, ["one", "two", "three"]),
  ]);
  assert.equal(multiProp.type, MAPI_TYPE.STRING);
  assert.equal(multiProp.num_values, 3);
  assert.deepEqual(multiProp.values, ["one", "two", "three"]);

  const records = await parseTnef(
    buildTnef([
      mapiPropsAttribute([
        mapiMultiStringProperty(MAPI_PROP.SUBJECT, ["one", "two"]),
        mapiBinaryProperty(MAPI_PROP.CONVERSATION_TOPIC, binaryValue),
      ]),
    ]),
    { attach_raw_mapi: true },
  );

  assert.equal(records.length, 1);
  assert.equal(
    Buffer.from(records[0].bytes).toString(),
    [
      "SUBJECT: type=STRING; num-values=2; value='one'",
      "CONVERSATION_TOPIC: type=BINARY; data=base64,AAEC/f7/",
      "",
    ].join("\n"),
  );
});

test("B06 property names, fallback IDs, and GUID-prefixed properties parse", async () => {
  const guidValue = {
    data1: 0x01020304,
    data2: 0x0506,
    data3: 0x0708,
    data4: [9, 10, 11, 12, 13, 14, 15, 16],
  };
  const namedProperty = mapiNamedScalarProperty(
    0x1234,
    MAPI_TYPE.INT,
    42,
    {
      guid: guidValue,
      names: ["X-Test-Property"],
    },
  );

  const [named] = await readMapiProperties([namedProperty]);
  // A property name with 0x8000 set is GUID-prefixed; the parser strips the
  // flag from the numeric name but keeps guid / names for display purposes.
  assert.equal(named.type, MAPI_TYPE.INT);
  assert.equal(named.name, 0x8000 | 0x1234);
  assert.equal(named.guid.data1, guidValue.data1);
  assert.equal(named.guid.data2, guidValue.data2);
  assert.equal(named.guid.data3, guidValue.data3);
  assert.deepEqual(Array.from(named.guid.data4), guidValue.data4);
  assert.equal(named.num_names, 1);
  assert.deepEqual(named.names, ["X-Test-Property"]);
  assert.equal(named.num_values, 1);
  assert.deepEqual(named.values, [42]);

  const namedRaw = await parseTnef(
    buildTnef([mapiPropsAttribute([namedProperty])]),
    { attach_raw_mapi: true },
  );
  assert.equal(
    Buffer.from(namedRaw[0].bytes).toString(),
    "9234: type=INT; value='42'\n",
  );

  async function rawNameFor(messageClass, property) {
    const attributes = [mapiPropsAttribute([property])];
    if (messageClass) {
      attributes.unshift(messageClassAttribute(messageClass));
    }
    const records = await parseTnef(buildTnef(attributes), {
      attach_raw_mapi: true,
    });
    const rawBody = records.find((record) => record.contentType === "text/plain");
    return Buffer.from(rawBody.bytes).toString();
  }

  const messageClassProperty = mapiScalarProperty(
    MAPI_PROP.MESSAGE_CLASS,
    MAPI_TYPE.INT,
    7,
  );
  assert.equal(
    await rawNameFor("IPM.Appointment", messageClassProperty),
    "MEETING_OWNER_CRITICAL_CHANGE: type=INT; value='7'\n",
  );
  assert.equal(
    await rawNameFor("IPM.Note", messageClassProperty),
    "MESSAGE_CLASS: type=INT; value='7'\n",
  );
  assert.equal(
    await rawNameFor(
      "IPM.Note",
      mapiScalarProperty(0x7abc, MAPI_TYPE.INT, 9),
    ),
    "7abc: type=INT; value='9'\n",
  );
});

test("B07 RTF decoding matches the source and rejects size mismatches", async () => {
  const parser = await loadParser();
  const decodeRtf = (bytes) => {
    const binary = bytesToBinary(bytes);
    return parser.rtf_data_parse(binary, binary.length);
  };

  const source = "{\\rtf1\\ansi Hello MELA body}";
  assert.equal(decodeRtf(rtfUncompressedData(source)), source);
  assert.equal(decodeRtf(rtfCompressedData(source)), source);

  const longSource = `{\\rtf1\\ansi ${"The quick brown fox jumps over the lazy dog. ".repeat(160)}END}`;
  assert.ok(longSource.length > 4096);
  const compressed = rtfCompressedData(longSource);
  assert.ok(compressed.length < longSource.length);
  assert.equal(decodeRtf(compressed), longSource);

  const valid = bytesToBinary(rtfUncompressedData(source));
  assert.equal(parser.rtf_data_parse(valid, valid.length - 1), null);
  assert.equal(parser.rtf_data_parse(valid.slice(0, -1), valid.length - 1), null);

  const records = await parseTnef(
    buildTnef([
      mapiPropsAttribute([
        mapiBinaryProperty(MAPI_PROP.RTF_COMPRESSED, compressed),
      ]),
    ]),
  );
  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "body_part_0.rtf");
  assert.equal(records[0].contentType, "application/rtf");
  assert.equal(Buffer.from(records[0].bytes).toString(), longSource);
});
