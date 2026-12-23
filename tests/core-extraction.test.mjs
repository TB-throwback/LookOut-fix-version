import test from "node:test";
import assert from "node:assert/strict";
import {
  attachmentAttributes,
  buildTnef,
  codepageAttribute,
  latin1,
} from "./helpers/tnef-builder.mjs";
import { parseTnef } from "./helpers/parser-loader.mjs";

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

test("E03 duplicate filenames receive deterministic unique names", async () => {
  const input = buildTnef([
    ...attachmentAttributes({ filename: "report.txt", data: "first" }),
    ...attachmentAttributes({ filename: "report.txt", data: "second" }),
  ]);

  const firstRun = await parseTnef(input);
  const secondRun = await parseTnef(input);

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
