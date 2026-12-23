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

// Mirrors the explicit list in src/build.sh, including api/LegacyPrefs/README.md.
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

export function buildXpi(outputPath = DEFAULT_OUTPUT) {
  const archiveEntries = {};

  for (const archivePath of listPackagedFiles()) {
    const sourcePath = join(SOURCE_DIR, archivePath);
    archiveEntries[archivePath] = new Uint8Array(readFileSync(sourcePath));
  }

  const archive = zipSync(archiveEntries, { level: 9 });
  writeFileSync(outputPath, archive);
  return outputPath;
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const outputPath = buildXpi();
  console.log(`Built ${relative(REPO_ROOT, outputPath)}`);
}
