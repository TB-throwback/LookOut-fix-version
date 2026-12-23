/**
 * Synthetic RFC 5322 message builder for integration tests.
 *
 * Produces raw `.eml` text at test time so integration scenarios can be seeded
 * into a Thunderbird local folder without committing binary fixtures. TNEF
 * payloads are produced by `./tnef-builder.mjs` and embedded as a base64
 * attachment, usually named `winmail.dat` (LookOut also recognises the
 * `application/ms-tnef` content type).
 *
 * The output uses CRLF line endings and base64 line wrapping per RFC 2045.
 * Non-ASCII headers are not encoded; keep division of labour simple and use
 * ASCII headers/subjects in fixtures.
 */

import { buildTnef } from "./tnef-builder.mjs";

const CRLF = "\r\n";
export const DEFAULT_BOUNDARY = "lookout-mime-boundary";

// RFC 2045 base64 body: wrap at 76 columns, CRLF separated.
export function base64Body(bytes, width = 76) {
  const encoded = Buffer.from(bytes).toString("base64");
  const lines = [];
  for (let i = 0; i < encoded.length; i += width) {
    lines.push(encoded.slice(i, i + width));
  }
  return lines.join(CRLF);
}

// RFC 5322 date-time in UTC. `toUTCString()` yields RFC 1123 ("GMT"); rewrite
// the zone to the numeric "+0000" form RFC 5322 prefers.
export function rfc5322Date(date) {
  return date.toUTCString().replace(/GMT$/, "+0000");
}

/**
 * Build one raw message.
 *
 * @param {object} options
 * @param {string} [options.from]
 * @param {string} [options.to]
 * @param {string} [options.subject]
 * @param {Date}   [options.date]
 * @param {string} [options.body]        Plain-text body (first MIME part).
 * @param {Array<{filename: string, contentType?: string, bytes: Uint8Array|number[]}>} [options.attachments]
 * @param {string} [options.boundary]
 * @param {Record<string,string>} [options.headers] Extra top-level headers.
 * @returns {string}
 */
export function buildMessage(options = {}) {
  const {
    from = "Sender <sender@example.com>",
    to = "Recipient <recipient@example.com>",
    subject = "LookOut test message",
    date = new Date(Date.UTC(2025, 0, 2, 3, 4, 5)),
    body = "Plain text body.",
    attachments = [],
    boundary = DEFAULT_BOUNDARY,
    headers = {},
  } = options;

  const lines = [
    `From: ${from}`,
    `To: ${to}`,
    `Subject: ${subject}`,
    `Date: ${rfc5322Date(date)}`,
    "MIME-Version: 1.0",
  ];

  for (const [name, value] of Object.entries(headers)) {
    lines.push(`${name}: ${value}`);
  }

  lines.push(`Content-Type: multipart/mixed; boundary="${boundary}"`);
  lines.push("");
  lines.push(`--${boundary}`);
  lines.push("Content-Type: text/plain; charset=utf-8");
  lines.push("Content-Transfer-Encoding: 8bit");
  lines.push("");
  lines.push(body);

  for (const attachment of attachments) {
    const {
      filename,
      contentType = "application/octet-stream",
      bytes,
    } = attachment;
    lines.push(`--${boundary}`);
    lines.push(`Content-Type: ${contentType}; name="${filename}"`);
    lines.push("Content-Transfer-Encoding: base64");
    lines.push(`Content-Disposition: attachment; filename="${filename}"`);
    lines.push("");
    lines.push(base64Body(bytes));
  }

  lines.push(`--${boundary}--`);
  lines.push("");
  return lines.join(CRLF);
}

// Serialise TNEF attributes (as returned by `attachmentAttributes(...)` etc.)
// into the bytes of a `winmail.dat`.
export function winmailDatBytes(tnefAttributes) {
  return Uint8Array.from(buildTnef(tnefAttributes));
}

/**
 * Convenience wrapper: one TNEF attachment inside a normal message.
 *
 * @param {object} options
 * @param {string} [options.tnefFilename]   Attachment name (default winmail.dat).
 * @param {string} [options.tnefContentType] Attachment MIME type.
 * @param {Array}  [options.tnefAttributes] TNEF attributes for the payload.
 */
export function buildTnefMessage(options = {}) {
  const {
    tnefFilename = "winmail.dat",
    tnefContentType = "application/ms-tnef",
    tnefAttributes = [],
    attachments = [],
    ...messageOptions
  } = options;

  return buildMessage({
    ...messageOptions,
    attachments: [
      {
        filename: tnefFilename,
        contentType: tnefContentType,
        bytes: winmailDatBytes(tnefAttributes),
      },
      ...attachments,
    ],
  });
}

// Test helper: pull the base64 payload of the part with the given filename.
export function extractBase64Part(message, filename) {
  const marker = `Content-Disposition: attachment; filename="${filename}"${CRLF}${CRLF}`;
  const start = message.indexOf(marker);
  if (start < 0) {
    throw new Error(`No attachment part named ${filename}`);
  }
  const from = start + marker.length;
  const end = message.indexOf(`${CRLF}--`, from);
  return message.slice(from, end < 0 ? undefined : end).replace(/\r\n/g, "");
}
