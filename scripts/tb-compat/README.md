# Thunderbird compatibility tooling

Automated checks that load the built LookOut extension into **real Thunderbird
builds**. This is separate from the Node test suite (`npm test`), which covers
the parser but never touches Thunderbird.

## Why two XPI variants

`src/manifest.json` declares `strict_max_version`. On a Thunderbird newer than
that cap the addon is `appDisabled` purely because of the manifest — which hides
whether the code (especially the `Attachment` Experiment API, the part that
actually breaks) still works. So we build and test two variants:

| Variant | Manifest | Proves |
| --- | --- | --- |
| **production** | as shipped | the normal release loads on supported channels |
| **unbounded** (`--relax-max-version`) | `strict_max_version` removed | the code/APIs still run on the newest builds |

`buildXpi(path, { relaxMaxVersion: true })` produces the unbounded variant
(`scripts/build-xpi.mjs`). It is test-only; the packaging contract test asserts
the shipped manifest keeps its cap.

## Usage

```sh
# Load the freshly-built production XPI on current stable
npm run tb:compat -- --channel stable

# Prove the code runs on the newest beta, cap removed
npm run tb:compat -- --channel beta --relax-max-version

# Pin an exact build and keep the temp dir for debugging
npm run tb:compat -- --version 161.0b1 --keep

# Reuse an already-installed Thunderbird
npm run tb:compat -- --binary /path/to/thunderbird
```

Options: `--channel <stable|beta|esr>`, `--version <v>`, `--xpi <path>`,
`--relax-max-version`, `--addon-id <id>`, `--binary <path>`, `--timeout <s>`,
`--log <path>`, `--keep`, `--no-headless`, `--no-xvfb`.

Exit codes: `0` loaded and enabled, `1` load/compatibility failure, `2`
infrastructure failure (download/extraction/launch).

## How it works

1. Download a Thunderbird build (`download.mozilla.org` "latest" per channel, or
   `archive.mozilla.org` for an explicit version) into a temp dir.
2. Create a throwaway profile with `scripts/tb-compat/user.js` prefs (no setup
   wizard, unsigned XPI allowed).
3. Install the extension two ways for robustness: enterprise policy
   (`<install>/distribution/policies.json` → `ExtensionSettings.force_installed`
   with a `file://` `install_url`) and a profile-side sideload
   (`<profile>/extensions/<id>.xpi`).
4. Launch under `xvfb-run` with `--headless --no-remote`.
5. Poll `<profile>/extensions.json` until the addon is `active` and not
   `appDisabled`/`userDisabled`, then terminate.

## Phase B: functional tests

`npm run tb:functional` (`scripts/tb-compat/functional.mjs`) loads the extension
into a real Thunderbird, seeds **synthetic emails generated at test time** into a
local folder, and checks LookOut decoded the expected attachments.

```sh
npm run tb:functional -- --channel stable --relax-max-version --timeout 180
```

- **No binaries, no IMAP.** Messages come from `scripts/tb-compat/scenarios.mjs`,
  which builds a TNEF payload with `tests/helpers/tnef-builder.mjs` and wraps it
  with `tests/helpers/mime-builder.mjs`. `scenarios.mjs` expectations are
  validated against the parser by `tests/tb-compat-scenarios.test.mjs`.
- **Seeding** happens over **Marionette** (`scripts/tb-compat/marionette.mjs`):
  a chrome-scope script copies each `.eml` into a `LookOutTest` local folder via
  `nsIMsgFolder.copyFileMessage`.
- **Assertion** opens each message and reads the live attachment list
  (`currentAttachments`), which is where LookOut adds its decoded files. Scenarios
  may also declare `expectTypes` to assert an attachment's live MIME type (used
  by `inferred-mime-attachment` for #111 and `embedded-message` for #96) and
  `expectEmlContains` to read a rebuilt `.eml` back and assert its content
  (`embedded-message`).

The chrome-scope scripts are version-sensitive; they are exercised in CI
(`functional` job) and expected to be iterated there. Additional scenarios
(junk filtering, `replace_body`, calendar) land as they are validated.

## Requirements

Linux with `tar` (plus `xz`/`bzip2`) and `xvfb-run` unless `--no-xvfb` is
passed; network access to Mozilla's download hosts. Thunderbird's runtime
libraries are installed in CI (see `.github/workflows/tb-compat.yml`).

## CI

`.github/workflows/tb-compat.yml` runs weekly and on demand:

- **production**: `esr`, `stable` — must pass.
- **unbounded**: `stable`, `beta` — proves newest-build compatibility.
- **functional**: `stable`, `beta` — synthetic local mail end-to-end (Phase B).
- **version-watch**: compares latest release/beta/ESR against the manifest cap
  and writes the comparison to the job summary (advisory early warning).
