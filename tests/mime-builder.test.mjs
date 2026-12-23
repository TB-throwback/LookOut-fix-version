/**
 * Unit tests for the synthetic MIME builder (tests/helpers/mime-builder.mjs).
 *
 * The builder is test infrastructure, so these checks keep it honest: the
 * generated message must look like real mail and the embedded TNEF payload must
 * decode back through the production parser. It guards the integration
 * fixtures that Phase B seeds into Thunderbird.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/mime-builder.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import {
  base64Body,
  buildMessage,
  buildTnefMessage,
  extractBase64Part,
  rfc5322Date,
  DEFAULT_BOUNDARY,
} from "./helpers/mime-builder.mjs";
import { attachmentAttributes } from "./helpers/tnef-builder.mjs";
import { parseTnef } from "./helpers/parser-loader.mjs";

test("MIME builder emits RFC 5322 headers and a multipart boundary", () => {
  const message = buildMessage({
    subject: "Hello",
    body: "Line one.",
    attachments: [
      { filename: "notes.txt", contentType: "text/plain", bytes: [1, 2, 3] },
    ],
  });

  assert.match(message, /^From: Sender <sender@example\.com>\r\n/);
  assert.match(message, /\r\nTo: Recipient <recipient@example\.com>\r\n/);
  assert.match(message, /\r\nSubject: Hello\r\n/);
  assert.match(message, /\r\nDate: Thu, 02 Jan 2025 03:04:05 \+0000\r\n/);
  assert.match(
    message,
    new RegExp(
      `\\r\\nContent-Type: multipart/mixed; boundary="${DEFAULT_BOUNDARY}"\\r\\n`,
    ),
  );
  assert.match(message, /\r\n--lookout-mime-boundary\r\n/);
  assert.match(message, /\r\n--lookout-mime-boundary--\r\n$/);
});

test("MIME builder base64-encodes attachment bodies with CRLF wrapping", () => {
  const bytes = Array.from({ length: 200 }, (_, index) => index & 0xff);
  const encoded = base64Body(bytes);
  for (const line of encoded.split("\r\n")) {
    assert.ok(line.length <= 76, `line too long: ${line.length}`);
  }
  assert.deepEqual([...Buffer.from(encoded, "base64")], bytes);
});

test("MIME builder embeds a TNEF payload that round-trips through the parser", async () => {
  const tnefAttributes = attachmentAttributes({
    filename: "report.txt",
    data: "hello attachment",
    mimeType: "text/plain",
  });

  const message = buildTnefMessage({
    subject: "TNEF message",
    tnefAttributes,
  });

  assert.match(message, /Content-Type: application\/ms-tnef; name="winmail\.dat"/);
  assert.match(message, /Content-Disposition: attachment; filename="winmail\.dat"/);

  const payload = Buffer.from(extractBase64Part(message, "winmail.dat"), "base64");
  const records = await parseTnef(new Uint8Array(payload));

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "report.txt");
  assert.equal(records[0].contentType, "text/plain");
  assert.equal(Buffer.from(records[0].bytes).toString(), "hello attachment");
});

test("rfc5322Date uses the numeric +0000 zone RFC 5322 prefers", () => {
  assert.equal(
    rfc5322Date(new Date(Date.UTC(2025, 0, 2, 3, 4, 5))),
    "Thu, 02 Jan 2025 03:04:05 +0000",
  );
});
