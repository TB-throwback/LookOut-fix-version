import { readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import { dirname, join, posix, relative, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { zipSync } from "fflate";

const REPO_ROOT = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const SOURCE_DIR = join(REPO_ROOT, "src");

export const DEFAULT_OUTPUT = join(
  REPO_ROOT,
  "lookout_fix_version-beta-tb.xpi",
);

// Mirrors the explicit list in src/build.sh.
export const PACKAGING_ENTRIES = [
  "_locales",
  "api",
  "icons",
  "options",
  "scripts",
  "background.html",
  "background.js",
  "message-content-script.js",
  "changes.txt",
  "LICENSE",
  "manifest.json",
];

function toArchivePath(filePath) {
  return filePath.split(sep).join(posix.sep);
}

function collectFiles(entry) {
  const absolutePath = join(SOURCE_DIR, entry);

  if (statSync(absolutePath).isDirectory()) {
    return readdirSync(absolutePath, { withFileTypes: true })
      .sort((a, b) => a.name.localeCompare(b.name))
      .flatMap((child) =>
        collectFiles(join(entry, child.name)),
      );
  }

  return [toArchivePath(entry)];
}

export function listPackagedFiles() {
  return PACKAGING_ENTRIES.flatMap(collectFiles).sort();
}

// Test-only manifest transform: drop `strict_max_version` so the extension can
// be loaded and exercised on Thunderbird releases newer than the declared cap.
// This isolates "the version cap blocks it" from "the code/APIs actually
// broke". Release builds never use this; the packaging contract test guards
// that the shipped manifest keeps its `strict_max_version`.
export function relaxManifestMaxVersion(manifestJson) {
  const manifest = JSON.parse(manifestJson);
  const gecko = manifest.browser_specific_settings?.gecko;
  if (gecko && "strict_max_version" in gecko) {
    delete gecko.strict_max_version;
  }
  return new TextEncoder().encode(`${JSON.stringify(manifest, null, 2)}\n`);
}

export function buildXpi(outputPath = DEFAULT_OUTPUT, { relaxMaxVersion = false } = {}) {
  const archiveEntries = {};

  for (const archivePath of listPackagedFiles()) {
    const sourcePath = join(SOURCE_DIR, archivePath);
    if (archivePath === "manifest.json" && relaxMaxVersion) {
      archiveEntries[archivePath] = relaxManifestMaxVersion(
        readFileSync(sourcePath, "utf8"),
      );
    } else {
      archiveEntries[archivePath] = new Uint8Array(readFileSync(sourcePath));
    }
  }

  const archive = zipSync(archiveEntries, { level: 9 });
  writeFileSync(outputPath, archive);
  return outputPath;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const outputPath = buildXpi(process.argv[2] ? resolve(process.argv[2]) : DEFAULT_OUTPUT);
  console.log(`Built ${relative(REPO_ROOT, outputPath)}`);
}
