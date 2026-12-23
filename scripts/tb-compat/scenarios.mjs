/**
 * Synthetic integration scenarios (Phase B).
 *
 * Each scenario is a raw RFC 5322 message generated at test time — no
 * committed binaries and no IMAP. The TNEF payload comes from the same
 * `tests/helpers/tnef-builder.mjs` encoder the unit suite uses, wrapped by
 * `tests/helpers/mime-builder.mjs`.
 *
 * Two expectations per scenario, because the parser and the extension differ:
 *   - `parserFiles`: filenames produced by `tnef_parse()` (asserted by
 *     tests/tb-compat-scenarios.test.mjs).
 *   - `expectFiles`: filenames LookOut adds to the message's live attachment
 *     list (asserted end-to-end by the functional runner). These can differ
 *     from `parserFiles`; e.g. `replace_body` (default on) consumes
 *     `body_part_0.html` and does not attach it.
 *
 * An optional `expectTypes` maps an expected attachment name to its MIME type.
 * It is asserted against the parser (`parserFiles` records) by the unit test and
 * against Thunderbird's live `currentAttachments` by the functional runner, so
 * issue #111 (inferred type) and #96 (embedded message) are covered end-to-end.
 * `expectEmlContains` lists substrings that must appear in a rebuilt `.eml`
 * attachment read back from Thunderbird (issue #96).
 *
 * Keeping expectations here — rather than adopting the upstream C tool's output
 * — is deliberate: these are our contracts.
 */

import {
  attachmentAttributes,
  buildTnef,
  embeddedMessageAttributes,
  IID_IMESSAGE,
  MAPI_PROP,
  mapiPropsAttribute,
  mapiStringProperty,
} from "../../tests/helpers/tnef-builder.mjs";
import { buildTnefMessage } from "../../tests/helpers/mime-builder.mjs";

export function scenarios() {
  return [
    {
      name: "simple-attachment",
      subject: "Simple TNEF attachment",
      description: "One TNEF attachment decodes to a file with its name and type.",
      message: buildTnefMessage({
        subject: "Simple TNEF attachment",
        tnefAttributes: attachmentAttributes({
          filename: "report.txt",
          data: "hello attachment",
          mimeType: "text/plain",
        }),
      }),
      parserFiles: ["report.txt"],
      expectFiles: ["report.txt"],
    },
    {
      name: "multiple-attachments",
      subject: "Two TNEF attachments",
      description: "Two TNEF attachments preserve order and independent metadata.",
      message: buildTnefMessage({
        subject: "Two TNEF attachments",
        tnefAttributes: [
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
        ],
      }),
      parserFiles: ["first.txt", "second.bin"],
      expectFiles: ["first.txt", "second.bin"],
    },
    {
      name: "html-body",
      subject: "TNEF with HTML body",
      description: "A TNEF HTML body becomes a decoded body part.",
      message: buildTnefMessage({
        subject: "TNEF with HTML body",
        tnefAttributes: [
          mapiPropsAttribute([
            mapiStringProperty(MAPI_PROP.BODY_HTML, "<p>Hello</p>", {
              unicode: true,
            }),
          ]),
          ...attachmentAttributes({
            filename: "image.png",
            data: [137, 80, 78, 71],
            mimeType: "image/png",
          }),
        ],
      }),
      // The parser emits the body part; LookOut consumes it as the message
      // body (replace_body defaults to true) and only attaches the image.
      parserFiles: ["body_part_0.html", "image.png"],
      expectFiles: ["image.png"],
    },
    {
      name: "junk-message",
      subject: "Junk TNEF message",
      description: "A junk-flagged message is skipped: nothing is decoded.",
      junk: true,
      message: buildTnefMessage({
        subject: "Junk TNEF message",
        tnefAttributes: attachmentAttributes({
          filename: "report.txt",
          data: "junk attachment",
          mimeType: "text/plain",
        }),
      }),
      parserFiles: ["report.txt"],
      // LookOut skips junk messages entirely, so the original winmail.dat
      // attachment is left in place and nothing is decoded.
      expectFiles: ["winmail.dat"],
    },
    {
      name: "inferred-mime-attachment",
      subject: "TNEF attachment with no MIME tag",
      description:
        "An attachment with no AttachMimeTag gets its type from the extension (#111).",
      message: buildTnefMessage({
        subject: "TNEF attachment with no MIME tag",
        tnefAttributes: attachmentAttributes({
          filename: "invoice.pdf",
          data: "%PDF-1.7",
        }),
      }),
      parserFiles: ["invoice.pdf"],
      expectFiles: ["invoice.pdf"],
      expectTypes: { "invoice.pdf": "application/pdf" },
    },
    {
      name: "embedded-message",
      subject: "TNEF with an embedded message",
      description:
        "An embedded message is rebuilt as a real .eml typed message/rfc822 (#96).",
      message: buildTnefMessage({
        subject: "TNEF with an embedded message",
        tnefAttributes: embeddedMessageAttributes({
          // A forwarded message: IID_IMessage + a nested TNEF stream whose
          // attMsgProps carry the headers and body.
          data: [
            ...IID_IMESSAGE,
            ...buildTnef([
              mapiPropsAttribute([
                mapiStringProperty(MAPI_PROP.SUBJECT, "Forwarded conversation"),
                mapiStringProperty(MAPI_PROP.BODY_HTML, "<p>Hello</p>", {
                  unicode: true,
                }),
              ]),
            ]),
          ],
          attachMethod: 5,
        }),
      }),
      parserFiles: ["tnef-part-0.eml"],
      expectFiles: ["tnef-part-0.eml"],
      expectTypes: { "tnef-part-0.eml": "message/rfc822" },
      // The rebuilt .eml must carry the forwarded message's headers and body.
      expectEmlContains: ["Subject: Forwarded conversation", "Hello"],
    },
  ];
}
