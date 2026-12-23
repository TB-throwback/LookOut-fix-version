/**
 * Core extraction tests (scenarios E01-E16).
 *
 * Covers how the parser turns TNEF attachment attributes into output records:
 * data / filename / MIME type, multiple attachments, duplicate-name handling,
 * missing-name fallback, codepage decoding, Unicode long filenames through the
 * wrapper, attachment dates, MIME-type inference from the extension (#111), and
 * embedded messages rebuilt as real `.eml` messages (#96).
 *
 * Workflow used throughout:
 *   1. Build a synthetic TNEF byte stream with helpers from
 *      ./helpers/tnef-builder.mjs.
 *   2. Parse it with parseTnef() or extractTnef() from
 *      ./helpers/parser-loader.mjs.
 *   3. Assert on the decoded records (filename, contentType, bytes, date).
 *
 * parseTnef() reports files through the parser's listener callback, while
 * extractTnef() goes one level higher through lookout.mjs and returns
 * File-object metadata. Use parseTnef() for most cases and extractTnef() when
 * the test needs the wrapper behaviour (E07).
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/core-extraction.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import {
  attachmentAttributes,
  attachmentDateAttribute,
  buildTnef,
  codepageAttribute,
  embeddedMessageAttributes,
  IID_IMESSAGE,
  latin1,
  MAPI_PROP,
  mapiPropsAttribute,
  mapiStringProperty,
  richAttachmentAttributes,
} from "./helpers/tnef-builder.mjs";
import { extractTnef, parseTnef } from "./helpers/parser-loader.mjs";

test("E01 minimal attachment carries data, filename, and MIME type", async () => {
  const input = buildTnef(
    attachmentAttributes({
      filename: "report.txt",
      data: "hello attachment",
      mimeType: "text/plain",
    }),
  );

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "report.txt");
  assert.equal(records[0].contentType, "text/plain");
  assert.equal(records[0].length, 16);
  assert.equal(Buffer.from(records[0].bytes).toString(), "hello attachment");
});

test("E02 multiple attachments preserve source order and independent metadata", async () => {
  const input = buildTnef([
    ...attachmentAttributes({
      filename: "first.txt",
      data: "first data",
      mimeType: "text/plain",
    }),
    ...attachmentAttributes({
      filename: "second.bin",
      data: [0, 1, 2, 3, 255],
      mimeType: "application/octet-stream",
    }),
  ]);

  const records = await parseTnef(input);

  assert.deepEqual(
    records.map((record) => record.filename),
    ["first.txt", "second.bin"],
  );
  assert.deepEqual(
    records.map((record) => record.contentType),
    ["text/plain", "application/octet-stream"],
  );
  assert.deepEqual(
    records.map((record) => record.length),
    [10, 5],
  );
  assert.equal(Buffer.from(records[0].bytes).toString(), "first data");
  assert.deepEqual([...records[1].bytes], [0, 1, 2, 3, 255]);
});

test("E03 duplicate filenames receive deterministic unique names", async () => {
  const input = buildTnef([
    ...attachmentAttributes({ filename: "report.txt", data: "first" }),
    ...attachmentAttributes({ filename: "report.txt", data: "second" }),
  ]);

  const firstRun = await parseTnef(input);
  const secondRun = await parseTnef(input);

  // A duplicate name is disambiguated by appending an index; the first claimant
  // keeps the original name. Parsing the same input twice must be identical.
  assert.deepEqual(
    firstRun.map((record) => record.filename),
    ["report.txt", "report.txt0"],
  );
  assert.deepEqual(
    secondRun.map((record) => record.filename),
    firstRun.map((record) => record.filename),
  );
  assert.notEqual(
    Buffer.from(firstRun[0].bytes).toString(),
    Buffer.from(firstRun[1].bytes).toString(),
  );
});

test("E03 regression: rich-message attribute order does not invent filename suffixes", async () => {
  // Outlook writes the attachment's MAPI property block (AttachLongFilename)
  // after AttachData, and repeats the name in the 8-bit AttachTitle. An
  // attachment must not collide with its own interim name.
  const distinct = buildTnef([
    ...richAttachmentAttributes({ filename: "image001.png", data: [1, 2, 3] }),
    ...richAttachmentAttributes({ filename: "image002.png", data: [4, 5, 6] }),
  ]);
  const distinctRecords = await parseTnef(distinct);
  assert.deepEqual(
    distinctRecords.map((record) => record.filename),
    ["image001.png", "image002.png"],
  );

  // Genuine duplicate names must still be de-duplicated in this order.
  const duplicates = buildTnef([
    ...richAttachmentAttributes({ filename: "report.pdf", data: [1, 2, 3] }),
    ...richAttachmentAttributes({ filename: "report.pdf", data: [4, 5, 6] }),
  ]);
  const duplicateRecords = await parseTnef(duplicates);
  assert.deepEqual(
    duplicateRecords.map((record) => record.filename),
    ["report.pdf", "report.pdf0"],
  );
});

test("E03 regression: rich message with an HTML body keeps decoded names intact", async () => {
  const input = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.BODY_HTML, "<p>hello</p>", { unicode: true }),
    ]),
    ...richAttachmentAttributes({ filename: "image001.png", data: [1, 2, 3] }),
  ]);

  const records = await parseTnef(input);
  assert.deepEqual(
    records.map((record) => record.filename),
    ["body_part_0.html", "image001.png"],
  );
});

test("E04 empty filename attributes use the tnef-part fallback sequence", async () => {
  const input = buildTnef([
    ...attachmentAttributes({ data: "one" }),
    ...attachmentAttributes({ data: "two" }),
  ]);

  const records = await parseTnef(input);

  assert.deepEqual(
    records.map((record) => record.filename),
    ["tnef-part-0", "tnef-part-1"],
  );
});

test("E05 codepage-decoded attachment filename is returned as Unicode", async () => {
  // The filename bytes are CP1252 (0xE9 == 'é'); the parser decodes them using
  // the OEM codepage attribute declared just before the attachment.
  const input = buildTnef([
    codepageAttribute(1252),
    ...attachmentAttributes({
      filenameBytes: latin1("café.txt"),
      data: "contents",
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "café.txt");
  assert.equal(Buffer.from(records[0].bytes).toString(), "contents");
});

test("E06 disable_filename_character_set bypasses codepage conversion", async () => {
  const input = buildTnef([
    codepageAttribute(1252),
    ...attachmentAttributes({
      filenameBytes: latin1("\x80.txt"),
      data: "contents",
    }),
  ]);

  const converted = await parseTnef(input);
  // CP1252 0x80 is the euro sign; disabling the conversion leaves the raw byte.
  assert.equal(converted[0].filename, "€.txt");

  const bypassed = await parseTnef(input, {
    disable_filename_character_set: true,
  });
  assert.equal(bypassed[0].filename, "\u0080.txt");
});

test("E07 wrapper preserves long Unicode filenames and strips directories", async () => {
  // longFilename travels as a Unicode ATTACH_LONG_FILENAME MAPI property; the
  // wrapper must keep the basename and drop the Windows directory prefix.
  const basename = `日本語-Ω-${"a".repeat(180)}.txt`;
  const input = buildTnef([
    codepageAttribute(1252),
    ...attachmentAttributes({
      longFilename: `C:\\Users\\alice\\Documents\\${basename}`,
      data: "unicode contents",
      mimeType: "text/plain",
    }),
  ]);

  const extracted = await extractTnef(input);

  assert.equal(extracted.length, 1);
  assert.equal(extracted[0].name, basename);
  assert.equal(extracted[0].type, "text/plain");
  assert.equal(
    Buffer.from(extracted[0].bytes).toString(),
    "unicode contents",
  );
});

test("E08 attachment callback exposes declared date and metadata", async () => {
  // The date attribute is a TNEF_DATE (7 little-endian uint16 fields) that the
  // callback exposes as record.date.
  const expectedDate = new Date(2025, 0, 2, 3, 4, 5);
  const input = buildTnef([
    ...attachmentAttributes({
      filename: "dated.txt",
      data: "dated contents",
      mimeType: "text/plain",
    }),
    attachmentDateAttribute({
      year: 2025,
      month: 1,
      day: 2,
      hour: 3,
      minute: 4,
      second: 5,
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "dated.txt");
  assert.equal(records[0].contentType, "text/plain");
  assert.equal(records[0].length, 14);
  assert.ok(records[0].date instanceof Date);
  assert.equal(records[0].date.getTime(), expectedDate.getTime());
  assert.equal(Buffer.from(records[0].bytes).toString(), "dated contents");
});

test("E09 attachment without a MIME tag derives its type from the extension (#111)", async () => {
  // Issue #111: a TNEF part that carries no AttachMimeTag (a common Outlook
  // omission) reached Thunderbird with a null content type, so opening it
  // failed. The filename (spaces and all) must survive and the type must be
  // inferred from the extension.
  const input = buildTnef([
    ...attachmentAttributes({
      filename: "my invoice.pdf",
      data: "%PDF-1.7",
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "my invoice.pdf");
  assert.equal(records[0].contentType, "application/pdf");
  assert.equal(Buffer.from(records[0].bytes).toString(), "%PDF-1.7");
});

test("E10 a generic MIME type is replaced using the extension (#111)", async () => {
  const input = buildTnef([
    ...attachmentAttributes({
      filename: "logo.png",
      data: [0x89, 0x50, 0x4e, 0x47],
      mimeType: "application/octet-stream",
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records[0].filename, "logo.png");
  assert.equal(records[0].contentType, "image/png");
});

test("E11 a declared non-generic MIME type is preserved (#111)", async () => {
  const input = buildTnef([
    ...attachmentAttributes({
      filename: "data.bin",
      data: [1, 2, 3],
      mimeType: "application/x-custom",
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records[0].contentType, "application/x-custom");
});

test("E12 an unknown extension with no MIME tag stays untyped (#111)", async () => {
  const input = buildTnef([
    ...attachmentAttributes({ filename: "mystery.quux", data: [1, 2, 3] }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records[0].filename, "mystery.quux");
  assert.equal(records[0].contentType, null);
});

test("E13 embedded message (ATTACH_METHOD 5) is rebuilt as a real .eml (#96)", async () => {
  // PidTagAttachMethod = 5 (ATTACH_EMBEDDED_MSG) marks a forwarded message,
  // whose PidTagAttachDataObject is IID_IMessage + a nested TNEF stream.
  const nested = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SUBJECT, "Forwarded note"),
      mapiStringProperty(MAPI_PROP.SENDER_NAME, "Alice"),
      mapiStringProperty(MAPI_PROP.SENDER_EMAIL_ADDRESS, "alice@example.com"),
      mapiStringProperty(MAPI_PROP.DISPLAY_TO, "Bob <bob@example.com>"),
      mapiStringProperty(MAPI_PROP.BODY_HTML, "<p>Forwarded body</p>", {
        unicode: true,
      }),
    ]),
  ]);
  const input = buildTnef([
    ...embeddedMessageAttributes({
      filename: "forwarded",
      data: [...IID_IMESSAGE, ...nested],
      attachMethod: 5,
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "forwarded.eml");
  assert.equal(records[0].contentType, "message/rfc822");

  // The decoded bytes must be a real message, not the raw TNEF binary.
  const eml = Buffer.from(records[0].bytes).toString("latin1");
  assert.equal(records[0].length, eml.length);
  assert.match(eml, /^From: Alice <alice@example\.com>\r\n/);
  assert.match(eml, /\r\nTo: Bob <bob@example\.com>\r\n/);
  assert.match(eml, /\r\nSubject: Forwarded note\r\n/);
  assert.match(eml, /\r\nContent-Type: text\/html\r\n/);
  assert.match(eml, /<p>Forwarded body<\/p>\r\n$/);
});

test("E14 embedded message detected by its IID_IMessage payload is rebuilt (#96)", async () => {
  // Even without AttachMethod, a PidTagAttachDataObject value that begins with
  // IID_IMessage is an embedded message; a nameless one falls back to the
  // parser's usual tnef-part-N name. A plain-text body comes from PidTagBody.
  const nested = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SUBJECT, "Re: forwarded"),
      mapiStringProperty(MAPI_PROP.BODY, "plain text body"),
    ]),
  ]);
  const input = buildTnef([
    ...embeddedMessageAttributes({
      data: [...IID_IMESSAGE, ...nested],
      attachMethod: null,
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "tnef-part-0.eml");
  assert.equal(records[0].contentType, "message/rfc822");

  const eml = Buffer.from(records[0].bytes).toString("latin1");
  assert.match(eml, /^Subject: Re: forwarded\r\n/m);
  assert.match(eml, /\r\nContent-Type: text\/plain/);
  assert.match(eml, /plain text body/);
});

test("E15 an embedded-message payload that is not a nested TNEF is not typed message/rfc822 (#96)", async () => {
  // Never claim message/rfc822 for bytes we cannot rebuild into a message.
  const input = buildTnef([
    ...embeddedMessageAttributes({
      filename: "forwarded",
      data: latin1("this is not a nested tnef stream"),
      attachMethod: 5,
    }),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "forwarded");
  assert.equal(records[0].contentType, null);
});

test("E16 embedded message attachments become base64 MIME parts (#96)", async () => {
  const nested = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SUBJECT, "With attachment"),
      mapiStringProperty(MAPI_PROP.BODY_HTML, "<p>See attached</p>", {
        unicode: true,
      }),
    ]),
    ...attachmentAttributes({
      filename: "image.png",
      data: [137, 80, 78, 71],
      mimeType: "image/png",
    }),
  ]);
  const input = buildTnef([
    ...embeddedMessageAttributes({
      filename: "forwarded",
      data: [...IID_IMESSAGE, ...nested],
      attachMethod: 5,
    }),
  ]);

  const records = await parseTnef(input);
  const eml = Buffer.from(records[0].bytes).toString("latin1");

  assert.match(eml, /Content-Type: multipart\/mixed; boundary="[^"]+"/);
  assert.match(eml, /\r\nContent-Type: image\/png; name="image\.png"\r\n/);
  assert.match(eml, /Content-Disposition: attachment; filename="image\.png"/);
  assert.match(eml, /Content-Transfer-Encoding: base64/);
});
