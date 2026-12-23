/**
 * Robustness and security tests (scenarios R01, R02, R03, R05).
 *
 * Covers malformed / truncated input, oversized declared lengths and bad
 * checksums, unsafe path fragments in filenames, and resource bounds on MAPI
 * counts and RTF expansion. R04 (the seeded fuzz harness) lives in
 * tests/robustness-fuzz.test.mjs.
 *
 * The parser's internal `assert()` only logs and never throws, so every
 * assertion here targets externally visible behaviour (return values, thrown
 * errors, emitted files) rather than internal state.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/robustness-security.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import {
  attachmentAttributes,
  buildTnef,
  latin1,
  LVL_MESSAGE,
  tnefAttribute,
  textBodyAttribute,
  TNEF_ATTR,
  TNEF_TYPE,
} from "./helpers/tnef-builder.mjs";
import {
  bytesToBinary,
  extractTnef,
  loadParser,
  loadWrapper,
  parseTnef,
} from "./helpers/parser-loader.mjs";

const END_OF_INPUT = /Trying to read beyond the end of the arrayBuffer/;

test("R01 malformed and truncated inputs fail safely", async () => {
  const { PseudoInputStream } = await loadWrapper();
  const stream = new PseudoInputStream();
  await stream.setFile(
    new File([Uint8Array.from([1, 2, 3])], "three-bytes.bin"),
  );

  assert.equal(stream.available(), 3);
  assert.throws(() => stream.readByteArray(4), END_OF_INPUT);
  assert.doesNotThrow(() => stream.readByteArray(3));
  assert.equal(stream.available(), 0);
  assert.throws(() => stream.read8(), END_OF_INPUT);

  await assert.rejects(() => parseTnef(new Uint8Array()), END_OF_INPUT);

  const wrongSignature = new Uint8Array([0, 0, 0, 0]);
  assert.deepEqual(await parseTnef(wrongSignature), []);

  const signatureOnly = new Uint8Array([0x78, 0x9f, 0x3e, 0x22]);
  await assert.rejects(() => parseTnef(signatureOnly), END_OF_INPUT);

  const truncatedHeader = new Uint8Array([
    0x78,
    0x9f,
    0x3e,
    0x22,
    0x00,
    0x00,
    0x02,
    0x0f,
    0x80,
    0x06,
    0x00,
  ]);
  assert.deepEqual(await parseTnef(truncatedHeader), []);

  const validAttachment = buildTnef(
    attachmentAttributes({
      filename: "truncated.bin",
      data: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10],
    }),
  );
  const truncatedPayload = validAttachment.slice(0, -5);
  assert.deepEqual(await parseTnef(truncatedPayload), []);
});

test("R02 oversized declared length terminates and bad checksums continue", async () => {
  // Patch the 4-byte attribute length field: it starts after the TNEF
  // signature (4) + key (2) + level (1) + name (2) + type (2) = offset 11.
  function withDeclaredLength(tnef, length) {
    const copy = Uint8Array.from(tnef);
    copy[11] = length & 0xff;
    copy[12] = (length >>> 8) & 0xff;
    copy[13] = (length >>> 16) & 0xff;
    copy[14] = (length >>> 24) & 0xff;
    return copy;
  }

  const validAttribute = attachmentAttributes({
    filename: "oversized.bin",
    data: [1, 2, 3, 4],
  });
  const streamWithTrailing = buildTnef([
    ...validAttribute,
    textBodyAttribute("trailing body"),
  ]);

  const oversized = withDeclaredLength(
    streamWithTrailing,
    streamWithTrailing.length + 128,
  );
  assert.deepEqual(await parseTnef(oversized), []);

  const badChecksum = Uint8Array.from(buildTnef(validAttribute));
  badChecksum[badChecksum.length - 1] ^= 0xff;
  const records = await parseTnef(badChecksum);
  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "oversized.bin");
  assert.deepEqual(Array.from(records[0].bytes), [1, 2, 3, 4]);
});

test("R03 path fragments, NUL, and control characters become safe basenames", async () => {
  const rawNames = [
    "../secret.txt",
    "..\\win.txt",
    "/etc/passwd",
    "C:\\Windows\\system.ini",
    "mixed/path\\name.txt",
    "nul\0byte.txt",
    "bad\x01name.txt",
    "..",
    ".",
  ];

  const input = buildTnef(
    rawNames.flatMap((name, index) =>
      attachmentAttributes({
        filenameBytes: latin1(name),
        data: [index + 1, index + 1, index + 1],
      }),
    ),
  );

  const extracted = await extractTnef(input);
  const names = extracted.map((item) => item.name);

  assert.deepEqual(names, [
    "secret.txt",
    "win.txt",
    "passwd",
    "system.ini",
    "name.txt",
    "nulbyte.txt",
    "bad_name.txt",
    "attachment",
    "attachment",
  ]);

  for (const name of names) {
    assert.ok(name.length > 0);
    assert.equal(/[\\/\0]/.test(name), false);
    assert.equal(/[\u0000-\u001f\u007f]/.test(name), false);
    assert.notEqual(name, ".");
    assert.notEqual(name, "..");
  }
});

test("R05 oversized MAPI counts and RTF expansions are rejected", async () => {
  const parser = await loadParser();

  // A property count larger than the buffer could possibly hold must be
  // rejected before any array is allocated from it.
  const hugePropertyCount = bytesToBinary([
    0xff, 0xff, 0xff, 0xff, 0, 0, 0, 0,
  ]);
  assert.equal(
    parser.mapi_attr_read(hugePropertyCount, hugePropertyCount.length),
    null,
  );

  const hugeValueCount = bytesToBinary([
    0x01, 0x00, 0x00, 0x00, // num_properties = 1
    0x1e, 0x00, // type = STRING
    0x37, 0x00, // name = SUBJECT
    0xff, 0xff, 0xff, 0xff, // num_values
  ]);
  assert.equal(
    parser.mapi_attr_read(hugeValueCount, hugeValueCount.length),
    null,
  );

  const oversizedRtf = bytesToBinary([
    12, 0, 0, 0, // compressed size
    0xff, 0xff, 0xff, 0xff, // uncompressed size
    0x4c, 0x5a, 0x46, 0x75, // compressed RTF magic
    0, 0, 0, 0, // checksum
  ]);
  assert.equal(parser.rtf_data_parse(oversizedRtf, oversizedRtf.length), null);

  // End-to-end: a bogus MAPI count embedded in a TNEF stream must yield no
  // body parts rather than throw or allocate.
  const bogusMapiAttribute = tnefAttribute(
    LVL_MESSAGE,
    TNEF_ATTR.MAPI_PROPS,
    TNEF_TYPE.BYTE,
    [0xff, 0xff, 0xff, 0xff, 0, 0, 0, 0],
  );
  assert.deepEqual(await parseTnef(buildTnef([bogusMapiAttribute])), []);
});
