/**
 * Preference tests (scenarios I01, I02).
 *
 * I01 and I02 test the storage helpers directly (src/scripts/storage.mjs):
 * applying defaults and stored overrides, and migrating legacy LookOut
 * preferences. These are the two "initial" integration scenarios.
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
import { getPrefs, migratePrefs } from "../src/scripts/storage.mjs";

const EXPECTED_DEFAULTS = {
  attach_raw_mapi: false,
  disable_filename_character_set: false,
  remove_winmail_dat: true,
  replace_body: true,
  strict_contenttype: true,
  debug_enabled: false,
  body_part_prefix: "body_part_",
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

test("I02 migratePrefs moves LookOut legacy prefs only", async () => {
  const prefix = "extensions.lookout.";
  const legacy = new Map([
    [`${prefix}replace_body`, false],
    [`${prefix}body_part_prefix`, "custom_"],
    ["unrelated.preference", "keep-me"],
  ]);
  const local = new Map();
  const cleared = [];

  globalThis.browser = {
    LegacyPrefs: {
      async getUserPref(name) {
        return legacy.has(name) ? legacy.get(name) : null;
      },
      async clearUserPref(name) {
        cleared.push(name);
        legacy.delete(name);
      },
    },
    storage: {
      local: {
        async set(values) {
          for (const [key, value] of Object.entries(values)) {
            local.set(key, value);
          }
        },
      },
    },
  };

  await migratePrefs();

  assert.deepEqual(Object.fromEntries(local), {
    replace_body: false,
    body_part_prefix: "custom_",
  });
  assert.deepEqual(cleared.sort(), [
    `${prefix}body_part_prefix`,
    `${prefix}replace_body`,
  ]);
  assert.equal(legacy.get("unrelated.preference"), "keep-me");
  assert.equal(legacy.has(`${prefix}replace_body`), false);
  assert.equal(legacy.has(`${prefix}body_part_prefix`), false);
  for (const absentName of [
    "attach_raw_mapi",
    "debug_enabled",
    "disable_filename_character_set",
    "remove_winmail_dat",
    "strict_contenttype",
  ]) {
    assert.equal(local.has(absentName), false);
  }
});
