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
