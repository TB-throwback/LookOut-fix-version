/**
 * Preference test (scenario I01).
 *
 * `getPrefs()` (src/scripts/storage.mjs) reads `browser.storage.local`, the
 * WebExtension storage area. The LegacyPrefs experiment API and the legacy
 * preference migration have been removed.
 *
 * The remaining integration scenarios (I03-I06: junk filtering, attachment
 * eligibility, body replacement, calendar collection) are deferred and are not
 * covered here. They require extracting the message-orchestration logic out of
 * background.js into a testable module and driving it with a `browser` mock.
 *
 * Tests install a minimal `globalThis.browser` mock and never import
 * background.js, whose top-level code performs Thunderbird startup work. Keep
 * mocks as small as the code under test requires.
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/integration-preferences.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { getPrefs } from "../src/scripts/storage.mjs";

const EXPECTED_DEFAULTS = {
  attach_raw_mapi: false,
  disable_filename_character_set: false,
  remove_winmail_dat: true,
  replace_body: true,
  strict_contenttype: true,
  debug_enabled: false,
  body_part_prefix: "body_part_",
  junk_warning: true,
};

test("I01 getPrefs applies defaults and stored overrides", async () => {
  const stored = {};

  globalThis.browser = {
    storage: {
      local: {
        async get(defaults) {
          const result = { ...defaults };
          for (const key of Object.keys(defaults)) {
            if (Object.hasOwn(stored, key)) {
              result[key] = stored[key];
            }
          }
          return result;
        },
      },
    },
  };

  const defaults = await getPrefs();
  assert.deepEqual(defaults, EXPECTED_DEFAULTS);

  stored.replace_body = false;
  stored.body_part_prefix = "custom_";
  const overridden = await getPrefs();
  assert.deepEqual(overridden, {
    ...EXPECTED_DEFAULTS,
    replace_body: false,
    body_part_prefix: "custom_",
  });
});
