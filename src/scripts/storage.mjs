const PREF_DEFAULTS = {
  "attach_raw_mapi": false,
  "disable_filename_character_set": false,
  "remove_winmail_dat": true,
  "replace_body": true,
  "strict_contenttype": true,
  "debug_enabled": false,
  "body_part_prefix": "body_part_",
  "junk_warning": true,
}

export async function getPrefs() {
  // Preferences are stored with the WebExtension storage API. Passing the
  // defaults object returns the stored value for each key, or its default.
  return browser.storage.local.get(PREF_DEFAULTS)
}
