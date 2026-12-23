#!/usr/bin/env sh
#
# Bump the add-on version and build a versioned XPI.
#
#   scripts/bump-version.sh <version>      # e.g. 8.1, or 8.1.0
#   npm run release -- <version>
#
# Updates the top-level "version" in src/manifest.json (the add-on version) and
# "version" in package.json, then builds lookout_fix_version-<version>-tb.xpi.
# The unversioned `npm run build` output is left unchanged.
set -eu

version="${1:-}"
if [ -z "$version" ]; then
  echo "usage: scripts/bump-version.sh <version>   (e.g. 8.1)" >&2
  exit 2
fi

# --- update src/manifest.json and package.json ---
VERSION="$version" node <<'NODE'
const fs = require("fs");
const version = process.env.VERSION;

if (!/^\d+(\.\d+){1,2}$/.test(version)) {
  console.error(`error: version must look like X.Y or X.Y.Z (got '${version}')`);
  process.exit(2);
}

const writeJson = (path, value) =>
  fs.writeFileSync(path, JSON.stringify(value, null, 2) + "\n");

// The add-on version is the top-level "version" field of the manifest.
const manifest = JSON.parse(fs.readFileSync("src/manifest.json", "utf8"));
manifest.version = version;
writeJson("src/manifest.json", manifest);

// package.json needs a semver, so pad X.Y to X.Y.0.
const pkg = JSON.parse(fs.readFileSync("package.json", "utf8"));
pkg.version = version.split(".").length >= 3 ? version : `${version}.0`;
writeJson("package.json", pkg);
NODE

# --- build the versioned XPI ---
artifact="lookout_fix_version-${version}-tb.xpi"
node scripts/build-xpi.mjs "$artifact"

echo "Bumped to ${version} and built ${artifact}"
