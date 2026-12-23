# LookOut test suite

Behavioral tests for the LookOut TNEF/MAPI parser, the file-extraction wrapper,
the calendar/contact conversion, the preference helpers, and the packaged XPI.
The suite runs on Node's built-in test runner (`node:test` + `node:assert`) and
needs **no Thunderbird installation and no network access**.

This document explains how the suite is put together and what each file covers.

## Quick start

```sh
npm ci                 # one-time setup (installs fflate + webext-linter)
npm test               # run the whole suite
```

Run a single file or scenario while iterating:

```sh
node --test --test-concurrency=1 tests/core-extraction.test.mjs
node --test --test-concurrency=1 --test-name-pattern="E03" tests/core-extraction.test.mjs
```

Build and lint the packaged extension (not part of `npm test`):

```sh
npm run build          # writes lookout_fix_version-beta-tb.xpi
npm run lint:xpi       # lints the built XPI
```

## How the suite works

Every test follows the same three-step workflow:

1. **Build** a synthetic TNEF byte stream in code.
   Tests never check in binary `.dat` fixtures. Instead they describe the exact
   structure they need using the helpers in `tests/helpers/tnef-builder.mjs`.
   This keeps the inputs readable, reviewable, offline, and free of third-party
   (GPL) sample files.

2. **Parse** it with the production code.
   `tests/helpers/parser-loader.mjs` loads the real parser (`src/scripts/tnef.mjs`)
   and wrapper (`src/scripts/lookout.mjs`) into the test process, mirroring how
   `background.html` wires them together (see *Parser loading* below).

3. **Assert** on externally visible results.
   Records reported through the parser listener (`filename`, `contentType`,
   `bytes`, `date`), thrown errors, or files returned by the wrapper. The
   parser's internal `assert()` only logs, so tests must never rely on internal
   state.

```text
test file ──uses──▶ tests/helpers/tnef-builder.mjs   (synthetic bytes)
          ──uses──▶ tests/helpers/parser-loader.mjs  (production code)
                           │
                           ├─ evaluates src/scripts/mapi_props.js as a classic script
                           └─ imports src/scripts/tnef.mjs and src/scripts/lookout.mjs
```

The exact byte layouts (TNEF container, MAPI properties, compressed RTF) follow
public Microsoft specifications; see [Sources and references](#sources-and-references).

### Parser loading

`src/scripts/tnef.mjs` expects the `MAPI_*` constants from
`src/scripts/mapi_props.js` to exist as globals, exactly as `background.html`
provides them. `parser-loader.mjs` reproduces this by running `mapi_props.js`
through `vm.runInThisContext()` *before* importing `tnef.mjs`. Always call
`loadParser()` before touching parser internals.

### Serial execution

`tnef_parse()` stores preferences in module-global state, so the suite must run
with `--test-concurrency=1` (the `npm test` script already does). Tests should
set preferences per call via the second argument to `parseTnef()` /
`extractTnef()` rather than mutating globals.

## Directory layout

```text
tests/
  README.md                     this file
  core-extraction.test.mjs      E01-E16  attachments, names, MIME, codepages, dates
  body-mapi-rtf.test.mjs        B01-B07  bodies, MAPI properties, RTF
  calendar-contact.test.mjs     C01-C06  ICS / vCard conversion
  integration-preferences.test.mjs  I01      preference storage helpers
  robustness-security.test.mjs  R01-R03, R05  malformed input, paths, bounds
  robustness-fuzz.test.mjs      R04      opt-in seeded fuzz harness
  packaging-contract.test.mjs   P01      built XPI layout / allow-list
  mime-builder.test.mjs         unit tests for the synthetic MIME builder
  helpers/
    tnef-builder.mjs            synthetic TNEF / MAPI / RTF encoder
    mime-builder.mjs            synthetic RFC 5322 messages with TNEF parts
    parser-loader.mjs           loads production code; parse/extract helpers
    fuzz-runner.mjs             child-process entry point for R04
```

## Test files and scenarios

The scenario IDs match the catalog in the design notes under
`agents/lookout/testing/`. The suite covers **29 of the 33** catalog scenarios;
I03-I06 are deferred (see below). A few IDs beyond the catalog are regression
additions for reported issues (for example E09-E16 cover #111 and #96).

### `core-extraction.test.mjs` — E01-E16

How TNEF attachment attributes become output records.

| ID  | What it verifies |
| --- | --- |
| E01 | A minimal attachment carries data, filename, and MIME type. |
| E02 | Multiple attachments keep source order and independent metadata. |
| E03 | Duplicate filenames get deterministic unique names (`report.txt0`). |
| E04 | Empty filename attributes fall back to `tnef-part-N`. |
| E05 | Attachment filenames are decoded using the declared OEM codepage. |
| E06 | `disable_filename_character_set` bypasses codepage conversion. |
| E07 | The wrapper keeps long Unicode basenames and strips directory parts. |
| E08 | The attachment callback exposes the declared date and metadata. |
| E09 | A missing MIME tag is inferred from the extension, spaces intact (#111). |
| E10 | A generic MIME type is replaced using the extension (#111). |
| E11 | A declared non-generic MIME type is preserved (#111). |
| E12 | An unknown extension with no MIME tag stays untyped (#111). |
| E13 | An embedded message (`ATTACH_METHOD` 5) is rebuilt as a real `.eml` (#96). |
| E14 | An embedded message detected by its `IID_IMessage` payload is rebuilt (#96). |
| E15 | A non-TNEF embedded payload is not typed `message/rfc822` (#96). |
| E16 | Embedded-message attachments become base64 MIME parts (#96). |

### `body-mapi-rtf.test.mjs` — B01-B07

Body parts, MAPI property decoding, and RTF decompression. Mixes two seams: an
end-to-end TNEF parse and direct calls to exported helpers (`mapi_attr_read()`,
`rtf_data_parse()`).

| ID  | What it verifies |
| --- | --- |
| B01 | Text body respects default and custom `body_part_prefix`. |
| B02 | A multi-valued MAPI HTML body emits one part per value. |
| B03 | Raw MAPI dump follows `attach_raw_mapi`. |
| B04 | MAPI scalar properties decode and format correctly (including INT64, CLSID, NULL). |
| B05 | MAPI strings, binary values, and multi-value counts survive decoding. |
| B06 | Property names, id fallbacks, and GUID-prefixed properties parse. |
| B07 | RTF decoding matches the source and rejects declared size mismatches. |

### `calendar-contact.test.mjs` — C01-C06

Appointment-to-iCalendar (`.ics`) and contact-to-vCard (`.vcf`) conversion.

| ID  | What it verifies |
| --- | --- |
| C01 | An appointment emits an ICS event with summary and start/end times. |
| C02 | Organizer and required/optional attendees emit expected roles and addresses. |
| C03 | Recurrence day bits, occurrence limits, and all-day `VALUE=DATE` dates. |
| C04 | Output is the same UTC instant regardless of host timezone (child processes). |
| C05 | A contact emits a vCard with the supported fields. |
| C06 | Incomplete data is skipped and special characters are escaped everywhere. |

### `integration-preferences.test.mjs` — I01

Preference storage in `src/scripts/storage.mjs`, driven by a minimal
`globalThis.browser` mock. Preferences live in `browser.storage.local`; the
LegacyPrefs experiment API and its migration have been removed.

| ID  | What it verifies |
| --- | --- |
| I01 | `getPrefs()` applies defaults and stored overrides. |

### `robustness-security.test.mjs` — R01-R03, R05

Corrupt and hostile input. The parser's internal `assert()` only logs, so these
tests assert externally visible behaviour.

| ID  | What it verifies |
| --- | --- |
| R01 | Empty / wrong-signature / truncated input fails safely. |
| R02 | Oversized declared length consumes only available bytes; a bad checksum is logged and parsing continues. |
| R03 | Path fragments, NUL, and control characters become safe basenames. |
| R05 | Oversized MAPI counts and RTF expansions are rejected before allocating. |

### `robustness-fuzz.test.mjs` — R04 (opt-in)

A seeded mutation harness. It mutates a small valid corpus and parses each
mutation in a child process killed at a fixed deadline, so crashes/hangs are
recorded reproducibly from the seed. **Skipped by default** so normal CI stays
fast and offline.

```sh
LOOKOUT_FUZZ=1 node --test tests/robustness-fuzz.test.mjs
# optional: LOOKOUT_FUZZ_SEED, LOOKOUT_FUZZ_ITERATIONS, LOOKOUT_FUZZ_DEADLINE_MS
```

The child entry point is `tests/helpers/fuzz-runner.mjs`; it treats a normal
return and a controlled parse error as "survived", so only real crashes/signals
count as failures.

### `packaging-contract.test.mjs` — P01

Builds the real XPI with the shared helper (`scripts/build-xpi.mjs`) and checks
the archive layout, that every manifest-declared file is present, that the
archive matches the allow-list, and that test/dev files are excluded.

## Deferred scenarios

**I03-I06** are not implemented. They cover message orchestration in
`src/background.js` (junk filtering, attachment eligibility, body replacement,
calendar collection) and require extracting that logic into an importable module
and driving it with a `browser` mock. `background.js` is never imported directly
because its top-level code performs Thunderbird startup work.

## Helpers reference

### `helpers/tnef-builder.mjs`

Serialises synthetic TNEF/MAPI/RTF structures. See the file header for the
byte layouts. Key entry points:

- `buildTnef(attributes, { key })` — TNEF signature + key + attributes.
- `tnefAttribute(level, name, type, data)` — one attribute with checksum.
- `attachmentAttributes({ filename, longFilename, data, mimeType })` — the
  three-attribute block that makes up a normal attachment.
- `embeddedMessageAttributes({ filename, data, attachMethod })` — an attachment
  carrying an embedded message (`ATTACH_METHOD` 5 and/or an `IID_IMessage`-prefixed
  `ATTACH_DATA_OBJ` value) for the naming/typing rules (#96).
- `textBodyAttribute`, `messageClassAttribute`, `codepageAttribute`,
  `attachmentDateAttribute` — common message/attachment attributes.
- `buildMapi(properties)` + `mapiPropsAttribute(properties)` — a MAPI properties
  block wrapped in a TNEF attribute.
- `mapiScalarProperty`, `mapiStringProperty`, `mapiBinaryProperty`,
  `mapiMultiStringProperty`, and the `mapiNamed*` variants (GUID-prefixed).
- `rtfUncompressedData(input)` / `rtfCompressedData(input)` — RTF data with the
  production 4 KB circular-dictionary compression.
- `appointmentRecurrence({ ... })`, `minutesFrom1601(date)`, `PSETID_APPOINTMENT`.

Keep helpers small and scenario-specific: add one only when a test needs it, and
prefer building the exact bytes a case asserts over a general-purpose generator.

### `helpers/parser-loader.mjs`

- `loadParser()` / `loadWrapper()` — the production module namespaces.
- `parseTnef(input, prefs)` — decoded records via the parser listener.
- `extractTnef(input, prefs)` — `{ file, name, type, size, bytes }` via the wrapper.
- `binaryToBytes()` / `bytesToBinary()` — string ↔ `Uint8Array` helpers (the
  parser works on binary strings internally).

### `helpers/mime-builder.mjs`

Builds raw RFC 5322 `.eml` text at test time (no committed binaries) for
Thunderbird integration fixtures.

- `buildMessage({ from, to, subject, date, body, attachments })` — a
  `multipart/mixed` message; attachments are base64-encoded.
- `winmailDatBytes(tnefAttributes)` — TNEF bytes for a `winmail.dat`.
- `buildTnefMessage({ tnefAttributes, ... })` — convenience wrapper that embeds
  one TNEF attachment (default name `winmail.dat`, type `application/ms-tnef`).
- `extractBase64Part(message, filename)` — pull an attachment payload back out.

The TNEF payload is produced by `tnef-builder.mjs`, so integration fixtures reuse
the same synthetic encoder as the unit suite.

### `helpers/fuzz-runner.mjs`

Child-process entry point for R04. Not a test file; it is spawned by
`robustness-fuzz.test.mjs` with a base64-encoded input.

## Sources and references

The byte layouts in `tests/helpers/tnef-builder.mjs` and the parser in
`src/scripts/tnef.mjs` follow these public specifications. Prefer the Microsoft
Open Specifications for protocol details, and use the upstream implementation
only as a behavioural cross-check.

### TNEF container and attributes

- **[MS-OXTNEF] Transport Neutral Encapsulation Format (TNEF) Data Algorithm** —
  signature (`0x223E9F78`), legacy key, `attTnefVersion` / `attOEMCodePage`, the
  message/attachment attribute layout (level, ID, length, data, 16-bit checksum),
  and the `attMsgProps` / `attAttachment` counted property lists.
  <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxtnef/>
  - Attributes:
    <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxtnef/75945b39-b5c6-4f28-b84b-1c7c6ea1917f>
  - Encapsulated message and attachment properties (the MAPI property encoding
    the builder emits, including the named-property `0x8000` form):
    <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxtnef/c27c89ec-7f8b-48d3-9e27-dc7600d23854>
- **[MS-OXPROPS] Exchange Server Protocols Master Property List** — the `PidTag*`
  property ids and the `0x8000`+ named-property range.
  <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxprops/>

### MAPI property types and named properties

- **[MS-OXCDATA] Data Structures** — property type tags (`PtypString`,
  `PtypBinary`, `PtypInteger64`, `PtypCLSID`, ...), GUID layout, and value
  padding. <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxcdata/>
- **About named properties used by Outlook** — `PSETID_*` namespaces and the
  name-to-id mapping used by the appointment/contact properties.
  <https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/about-named-properties-used-outlook>
- **Transport-Neutral Encapsulation Format (TNEF)** (Outlook/MAPI overview) —
  conceptual background. <https://learn.microsoft.com/en-us/office/client-developer/outlook/mapi/transport-neutral-encapsulation-format-tnef>

### Compressed RTF (`PR_RTF_COMPRESSED`)

- **[MS-OXRTFCP] Rich Text Format (RTF) Compression Algorithm** — the 16-byte
  header (`COMPSIZE`, `RAWSIZE`, `COMPTYPE` = `LZFu` `0x75465A4C` / `MELA`
  `0x414C454D`, `CRC`), the 4096-byte circular dictionary seeded with the RTF
  prebuffer, control-byte runs, big-endian dictionary references, and the
  un-inverted CRC-32.
  <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxrtfcp/>
  - Header ABNF:
    <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxrtfcp/a1f226ed-31e3-4565-9d26-af3c6714c93f>
- **The Compressed RTF Format** (freeutils JTnef notes) — a widely cited,
  plain-language cross-check of the LZFu layout.
  <https://www.freeutils.net/source/jtnef/rtfcompressed>

### Appointment recurrence

- **[MS-OXOCAL] Appointment and Meeting Object Protocol** —
  `PidLidAppointmentRecur` (`RecurrencePattern`), recurrence frequency and
  pattern types, and the weekday bit flags used by `appointmentRecurrence()`.
  <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxocal/>
  - `RecurrencePattern` structure:
    <https://learn.microsoft.com/en-us/openspecs/exchange_server_protocols/ms-oxocal/cf7153b4-f8b5-4cb6-bf14-e78d21f94814>

## Conventions

- Use one concrete expected outcome per test; avoid "returns or throws" style
  assertions.
- Prefer generated inputs over committed fixtures; never vendor GPL sample files.
- Date assertions use absolute epoch values and UTC getters so they are
  timezone-independent. C04 proves this with child processes.
- Normalize line endings for ICS/VCF comparisons.
- Keep the GPL-2.0 upstream corpus out of `npm test`; it is an opt-in check.

## Adding a new test

1. Pick the scenario ID and add the test to the matching `*.test.mjs` file.
2. Build the smallest input that exercises it with the builder helpers.
3. Parse it with `parseTnef()` / `extractTnef()` (or a direct helper call for
   byte-level cases).
4. Assert on the emitted records, thrown error, or file metadata.
5. Run the file with `node --test --test-concurrency=1 <file>` and then the full
   `npm test`.

If a scenario needs new production behaviour, put the fix and its regression
test in the same change so the contract and the implementation stay together.
