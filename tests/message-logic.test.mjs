/**
 * Unit tests for the pure message-handling decisions in
 * src/scripts/message-logic.mjs (extracted from background.js).
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/message-logic.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import {
  isJunkMessage,
  isTnefCandidate,
  partitionDecodedFiles,
  shouldShowJunkWarning,
} from "../src/scripts/message-logic.mjs";

test("isJunkMessage flags junk messages and Junk folders", () => {
  assert.equal(isJunkMessage({ junk: true }), true);
  assert.equal(isJunkMessage({ folder: { specialUse: ["inbox", "junk"] } }), true);
  assert.equal(isJunkMessage({ junk: false, folder: { specialUse: ["inbox"] } }), false);
  assert.equal(isJunkMessage({}), false);
  assert.equal(isJunkMessage(undefined), false);
});

test("shouldShowJunkWarning defaults to on and honours the pref", () => {
  assert.equal(shouldShowJunkWarning({}), true);
  assert.equal(shouldShowJunkWarning({ junk_warning: true }), true);
  assert.equal(shouldShowJunkWarning({ junk_warning: false }), false);
});

test("isTnefCandidate honours strict_contenttype", () => {
  const strict = { strict_contenttype: true };
  const loose = { strict_contenttype: false };

  assert.equal(isTnefCandidate({ name: "winmail.dat" }, strict), true);
  assert.equal(
    isTnefCandidate({ name: "x", contentType: "application/ms-tnef" }, strict),
    true,
  );
  assert.equal(isTnefCandidate({ name: "photo.jpg", contentType: "image/jpeg" }, strict), false);

  // Non-strict mode treats every attachment as a candidate.
  assert.equal(isTnefCandidate({ name: "photo.jpg", contentType: "image/jpeg" }, loose), true);
});

test("partitionDecodedFiles keeps body_part_0.html when replace_body is off", () => {
  const files = [
    { name: "body_part_0.html", type: "text/html" },
    { name: "image.png", type: "image/png" },
  ];
  const { bodyFile, attachments } = partitionDecodedFiles(files, {
    partNamePrefix: "2",
    replaceBody: false,
  });
  assert.equal(bodyFile, null);
  assert.deepEqual(
    attachments.map((a) => a.name),
    ["body_part_0.html", "image.png"],
  );
});

test("partitionDecodedFiles consumes body_part_0.html when replace_body is on", () => {
  const files = [
    { name: "body_part_0.html", type: "text/html" },
    { name: "image.png", type: "image/png" },
  ];
  const { bodyFile, attachments } = partitionDecodedFiles(files, {
    partNamePrefix: "2",
    replaceBody: true,
  });
  assert.equal(bodyFile.name, "body_part_0.html");
  assert.deepEqual(attachments.map((a) => a.name), ["image.png"]);
});

test("partitionDecodedFiles skips parts already on the message", () => {
  const files = [{ name: "a.txt", type: "text/plain" }, { name: "b.txt", type: "text/plain" }];
  const { attachments } = partitionDecodedFiles(files, {
    partNamePrefix: "1",
    existingPartNames: new Set(["1.1"]),
  });
  assert.deepEqual(attachments.map((a) => a.name), ["b.txt"]);
  assert.equal(attachments[0].partName, "1.2");
});

test("partitionDecodedFiles collects calendar parts but still attaches them", () => {
  const ics = { name: "invite.ics", type: "text/calendar; method=REQUEST" };
  const { attachments, calendarInvitations } = partitionDecodedFiles([ics], {
    partNamePrefix: "3",
  });
  assert.deepEqual(attachments.map((a) => a.name), ["invite.ics"]);
  assert.equal(calendarInvitations.length, 1);
  assert.equal(calendarInvitations[0].file, ics);
  assert.equal(calendarInvitations[0].partName, "3.1");
});
