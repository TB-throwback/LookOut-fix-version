/**
 * Loads the production TNEF parser into the Node test process.
 *
 * Production wiring (background.html) evaluates `mapi_props.js` as a classic
 * script first, so its `MAPI_*` constants become globals, and then runs
 * `tnef.mjs`, which expects those globals to already exist. This loader mirrors
 * that exact order with `vm.runInThisContext()`, then dynamically imports
 * `tnef.mjs`. Always call `loadParser()` before touching parser internals.
 *
 * `lookout.mjs` (the stream / `File` wrapper) is imported after the parser;
 * Node 24 provides the global `File` it relies on.
 *
 * Exports:
 *   - loadParser()   -> the `tnef.mjs` module namespace (tnef_parse,
 *                       mapi_attr_read, rtf_data_parse, ...)
 *   - loadWrapper()  -> the `lookout.mjs` module namespace
 *                       (PseudoInputStream, TnefExtractor)
 *   - parseTnef()    -> decoded records reported by the parser listener
 *   - extractTnef()  -> { file, name, type, size, bytes } via TnefExtractor
 *   - binaryToBytes() / bytesToBinary() -> string<->Uint8Array helpers, since
 *                       the parser works on binary strings internally
 *
 * DEFAULT_PREFS mirrors the defaults in src/scripts/storage.mjs and is merged
 * with per-call overrides. Note: `tnef_parse()` stores preferences in
 * module-global state, so the suite runs with `--test-concurrency=1`.
 */

import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import vm from "node:vm";

const DEFAULT_PREFS = {
  attach_raw_mapi: false,
  disable_filename_character_set: false,
  remove_winmail_dat: true,
  replace_body: true,
  strict_contenttype: true,
  debug_enabled: false,
  debug_level: 5,
  body_part_prefix: "body_part_",
};

let mapiLoaded = false;

export async function loadParser() {
  if (!mapiLoaded) {
    const mapiPath = fileURLToPath(
      new URL("../../src/scripts/mapi_props.js", import.meta.url),
    );
    vm.runInThisContext(readFileSync(mapiPath, "utf8"), {
      filename: mapiPath,
    });
    mapiLoaded = true;
  }

  return import("../../src/scripts/tnef.mjs");
}

export async function loadWrapper() {
  await loadParser();
  return import("../../src/scripts/lookout.mjs");
}

export function binaryToBytes(data) {
  return Uint8Array.from(data, (char) => char.charCodeAt(0) & 0xff);
}

export function bytesToBinary(bytes) {
  return Array.from(bytes, (byte) => String.fromCharCode(byte)).join("");
}

export async function parseTnef(input, prefs = {}) {
  const parser = await loadParser();
  const { PseudoInputStream } = await loadWrapper();
  const stream = new PseudoInputStream();
  await stream.setFile(
    new File([input], "message.dat", { type: "application/ms-tnef" }),
  );

  const records = [];
  parser.tnef_parse(
    stream,
    null,
    {
      onTnefFile(data, filename, contentType, length, date) {
        records.push({
          data,
          bytes: binaryToBytes(data),
          filename,
          contentType,
          length,
          date,
        });
      },
    },
    { ...DEFAULT_PREFS, ...prefs },
  );

  return records;
}

export async function extractTnef(input, prefs = {}) {
  const { TnefExtractor } = await loadWrapper();
  const extractor = new TnefExtractor();
  const file = new File([input], "winmail.dat", {
    type: "application/ms-tnef",
  });
  const files = await extractor.parse(file, null, {
    ...DEFAULT_PREFS,
    ...prefs,
  });

  return Promise.all(
    files.map(async (extracted) => ({
      file: extracted,
      name: extracted.name,
      type: extracted.type,
      size: extracted.size,
      bytes: new Uint8Array(await extracted.arrayBuffer()),
    })),
  );
}
