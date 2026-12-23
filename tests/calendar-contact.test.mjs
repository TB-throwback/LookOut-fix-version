/**
 * Calendar and contact tests (scenarios C01-C06).
 *
 * Covers appointment -> iCalendar (.ics) and contact -> vCard (.vcf) output:
 * summary / times, organizer and attendees, recurrence rules and all-day dates,
 * timezone-independent UTC rendering, supported vCard fields, and escaping /
 * incomplete-data handling.
 *
 * Notes:
 *   - Date assertions use absolute epoch values and UTC getters, so they do not
 *     depend on the host timezone. C04 additionally spawns child processes with
 *     TZ set to prove the output is host-timezone independent.
 *   - Appointment-only properties live in the PSETID_APPOINTMENT namespace, so
 *     the builder emits them with mapiNamed*Property({ guid: PSETID_APPOINTMENT }).
 *   - These tests depend on production fixes that completed the conversion
 *     (recurrence day bits, all-day VALUE=DATE, vCard field escaping, mobile
 *     phone property id).
 *
 * Run just this file:
 *   node --test --test-concurrency=1 tests/calendar-contact.test.mjs
 */

import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  appointmentRecurrence,
  buildTnef,
  MAPI_PROP,
  MAPI_TYPE,
  mapiNamedBinaryProperty,
  mapiNamedScalarProperty,
  mapiNamedStringProperty,
  mapiPropsAttribute,
  mapiScalarProperty,
  mapiStringProperty,
  messageClassAttribute,
  minutesFrom1601,
  PSETID_APPOINTMENT,
} from "./helpers/tnef-builder.mjs";
import { parseTnef } from "./helpers/parser-loader.mjs";

test("C01 appointment data emits an ICS event with summary and times", async () => {
  const start = new Date(Date.UTC(2025, 0, 2, 3, 4, 5));
  const end = new Date(Date.UTC(2025, 0, 2, 4, 34, 5));
  const input = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.CONVERSATION_TOPIC, "Project sync"),
      mapiScalarProperty(MAPI_PROP.START_DATE, MAPI_TYPE.SYSTIME, start),
      mapiScalarProperty(MAPI_PROP.END_DATE, MAPI_TYPE.SYSTIME, end),
    ]),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "body_part_0.ics");
  assert.equal(records[0].contentType, "text/calendar");
  const ics = Buffer.from(records[0].bytes).toString();
  assert.match(ics, /^BEGIN:VCALENDAR\nMETHOD:REQUEST\n/);
  assert.match(ics, /\nBEGIN:VEVENT\n/);
  assert.match(ics, /\nSUMMARY:Project sync\n/);
  assert.match(ics, /\nDTSTART:20250102T030405Z\n/);
  assert.match(ics, /\nDTEND:20250102T043405Z\n/);
  assert.match(ics, /\nEND:VEVENT\nEND:VCALENDAR\n$/);
});

test("C02 appointment organizer and attendees emit expected roles and addresses", async () => {
  const input = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SENDER_NAME, "Organizer Name"),
      mapiStringProperty(
        MAPI_PROP.SENDER_EMAIL_ADDRESS,
        "organizer@example.com",
      ),
      mapiNamedStringProperty(
        MAPI_PROP.APPOINTMENT_REQUIRED_ATTENDEES,
        "Alice <alice@example.com>;Bob <bob@example.com>",
        { guid: PSETID_APPOINTMENT },
      ),
      mapiNamedStringProperty(
        MAPI_PROP.APPOINTMENT_OPTIONAL_ATTENDEES,
        "Carol <carol@example.com>",
        { guid: PSETID_APPOINTMENT },
      ),
    ]),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  const lines = Buffer.from(records[0].bytes).toString().split("\n");
  assert.ok(
    lines.includes(
      'ORGANIZER;PARTSTAT=ACCEPTED;ROLE=CHAIR;CN="Organizer Name":mailto:organizer@example.com',
    ),
  );
  assert.ok(
    lines.includes(
      'ATTENDEE;PARTSTAT=NEEDS-ACTION;ROLE=REQ-PARTICIPANT;RSVP=TRUE;CN="Alice":mailto:"alice@example.com"',
    ),
  );
  assert.ok(
    lines.includes(
      'ATTENDEE;PARTSTAT=NEEDS-ACTION;ROLE=REQ-PARTICIPANT;RSVP=TRUE;CN="Bob":mailto:"bob@example.com"',
    ),
  );
  assert.ok(
    lines.includes(
      'ATTENDEE;PARTSTAT=NEEDS-ACTION;ROLE=OPT-PARTICIPANT;RSVP=TRUE;CN="Carol":mailto:"carol@example.com"',
    ),
  );
});

test("C04 appointment instant renders as UTC regardless of host timezone", () => {
  const start = new Date(Date.UTC(2025, 0, 2, 3, 4, 5));
  const input = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiScalarProperty(MAPI_PROP.START_DATE, MAPI_TYPE.SYSTIME, start),
    ]),
  ]);
  const payload = Buffer.from(input).toString("base64");
  const parserUrl = new URL(
    "./helpers/parser-loader.mjs",
    import.meta.url,
  ).href;
  const script = `
    import { parseTnef } from ${JSON.stringify(parserUrl)};
    const records = await parseTnef(
      Buffer.from(${JSON.stringify(payload)}, "base64"),
    );
    process.stdout.write(Buffer.from(records[0].bytes));
  `;

  // A fresh child process is the only reliable way to change the host timezone
  // within one test run; the ICS output must still be UTC ("Z") in every case.
  for (const timeZone of ["UTC", "Asia/Tokyo", "America/Los_Angeles"]) {
    const result = spawnSync(
      process.execPath,
      ["--input-type=module", "-e", script],
      {
        encoding: "utf8",
        env: { ...process.env, TZ: timeZone },
      },
    );
    assert.equal(result.status, 0, result.stderr);
    assert.match(result.stdout, /\nDTSTART:20250102T030405Z\n/);
  }
});

test("C03 recurrence day rules and all-day dates encode correctly", async () => {
  const recurrenceStart = new Date(Date.UTC(2025, 0, 6));
  const recurrence = appointmentRecurrence({
    frequency: 0x200b,
    patternType: 0x0001,
    // 0x32 = 0b0110010 -> Monday (0x02), Thursday (0x10), Friday (0x20).
    dayBits: 0x32,
    period: 2,
    endType: 0x2022,
    occurrenceCount: 10,
    firstDateTime: minutesFrom1601(recurrenceStart),
    startDate: recurrenceStart,
    endDate: new Date(Date.UTC(2025, 2, 17)),
  });
  const recurrenceInput = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiNamedBinaryProperty(MAPI_PROP.APPOINTMENT_RECUR, recurrence, {
        guid: PSETID_APPOINTMENT,
      }),
    ]),
  ]);

  const recurrenceRecords = await parseTnef(recurrenceInput);
  assert.equal(recurrenceRecords.length, 1);
  const recurrenceLines = Buffer.from(recurrenceRecords[0].bytes)
    .toString()
    .split("\n");
  assert.ok(
    recurrenceLines.includes(
      "RRULE:FREQ=WEEKLY;INTERVAL=2;COUNT=10;BYDAY=MO,TH,FR",
    ),
  );

  const allDayStart = new Date(Date.UTC(2025, 0, 2));
  const allDayEnd = new Date(Date.UTC(2025, 0, 3));
  const allDayInput = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiNamedScalarProperty(
        MAPI_PROP.APPOINTMENT_ALL_DAY,
        MAPI_TYPE.BOOLEAN,
        1,
        { guid: PSETID_APPOINTMENT },
      ),
      mapiScalarProperty(MAPI_PROP.START_DATE, MAPI_TYPE.SYSTIME, allDayStart),
      mapiScalarProperty(MAPI_PROP.END_DATE, MAPI_TYPE.SYSTIME, allDayEnd),
    ]),
  ]);

  const allDayRecords = await parseTnef(allDayInput);
  assert.equal(allDayRecords.length, 1);
  const allDayLines = Buffer.from(allDayRecords[0].bytes)
    .toString()
    .split("\n");
  assert.ok(allDayLines.includes("DTSTART;VALUE=DATE:20250102"));
  assert.ok(allDayLines.includes("DTEND;VALUE=DATE:20250103"));
});

test("C05 contact data emits a vCard with supported fields", async () => {
  const input = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SENDER_SEARCH_KEY, "Alice Example"),
      mapiStringProperty(MAPI_PROP.COMPANY_NAME, "Example Corp"),
      mapiStringProperty(MAPI_PROP.TITLE, "Engineer"),
      mapiStringProperty(MAPI_PROP.CONTACT_BUSINESS_PHONE, "+1-555-0100"),
      mapiStringProperty(MAPI_PROP.CONTACT_HOME_PHONE, "+1-555-0101"),
      mapiStringProperty(MAPI_PROP.CONTACT_PRIMARY_PHONE, "+1-555-0102"),
      mapiStringProperty(MAPI_PROP.CONTACT_BUSINESS_PHONE_2, "+1-555-0103"),
      mapiStringProperty(MAPI_PROP.CONTACT_MOBILE_PHONE, "+1-555-0104"),
      mapiStringProperty(MAPI_PROP.CONTACT_OTHER_PHONE, "+1-555-0105"),
      mapiStringProperty(MAPI_PROP.CONTACT_BUSINESS_FAX, "+1-555-0106"),
    ]),
  ]);

  const records = await parseTnef(input);

  assert.equal(records.length, 1);
  assert.equal(records[0].filename, "body_part_0.vcf");
  assert.equal(records[0].contentType, "text/x-vcard");
  assert.equal(
    Buffer.from(records[0].bytes).toString(),
    [
      "BEGIN:VCARD",
      "PRODID:-//Mozilla//Mozilla Mail//EN",
      "VERSION:2.1",
      "FN:Alice Example",
      "ORG:Example Corp",
      "TITLE:Engineer",
      "TEL;TYPE=work,voice:+1-555-0100",
      "TEL;TYPE=home,voice:+1-555-0101",
      "TEL;TYPE=pref,voice:+1-555-0102",
      "TEL;TYPE=work,voice:+1-555-0103",
      "TEL;TYPE=voice:+1-555-0105",
      "TEL;TYPE=cell,voice:+1-555-0104",
      "TEL;TYPE=work,fax:+1-555-0106",
      "END:VCARD",
      "",
    ].join("\n"),
  );
});

test("C06 incomplete data is skipped and special characters are escaped everywhere", async () => {
  const incompleteAppointment = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SUBJECT, "no appointment fields"),
    ]),
  ]);
  assert.equal((await parseTnef(incompleteAppointment)).length, 0);

  const incompleteContact = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.CONTACT_BUSINESS_PHONE, "+1-555-0000"),
    ]),
  ]);
  assert.equal((await parseTnef(incompleteContact)).length, 0);

  const special = 'one,two;three "quote" "again" back\\slash\\here\nline2;done';
  // Backslash, newline, comma, semicolon, and quote must each be escaped in
  // every emitted field, not just the first occurrence of the character.
  const escaped =
    'one\\,two\\;three \\"quote\\" \\"again\\" back\\\\slash\\\\here\\nline2\\;done';

  const appointmentInput = buildTnef([
    messageClassAttribute("IPM.Appointment"),
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SENDER_NAME, special),
      mapiStringProperty(MAPI_PROP.SENDER_EMAIL_ADDRESS, "organizer@example.com"),
      mapiStringProperty(MAPI_PROP.CONVERSATION_TOPIC, special),
      mapiNamedStringProperty(MAPI_PROP.APPOINTMENT_LOCATION, special, {
        guid: PSETID_APPOINTMENT,
      }),
      mapiScalarProperty(
        MAPI_PROP.START_DATE,
        MAPI_TYPE.SYSTIME,
        new Date(Date.UTC(2025, 0, 2)),
      ),
    ]),
  ]);

  const appointmentRecords = await parseTnef(appointmentInput);
  assert.equal(appointmentRecords.length, 1);
  const appointmentLines = Buffer.from(appointmentRecords[0].bytes)
    .toString()
    .split("\n");
  assert.ok(
    appointmentLines.includes(
      'ORGANIZER;PARTSTAT=ACCEPTED;ROLE=CHAIR;CN="' +
        escaped +
        '":mailto:organizer@example.com',
    ),
  );
  assert.ok(appointmentLines.includes("SUMMARY:" + escaped));
  assert.ok(appointmentLines.includes("LOCATION:" + escaped));

  const contactInput = buildTnef([
    mapiPropsAttribute([
      mapiStringProperty(MAPI_PROP.SENDER_SEARCH_KEY, special),
      mapiStringProperty(MAPI_PROP.COMPANY_NAME, special),
      mapiStringProperty(MAPI_PROP.TITLE, special),
      mapiStringProperty(MAPI_PROP.CONTACT_BUSINESS_PHONE, special),
    ]),
  ]);

  const contactRecords = await parseTnef(contactInput);
  assert.equal(contactRecords.length, 1);
  const contactLines = Buffer.from(contactRecords[0].bytes)
    .toString()
    .split("\n");
  assert.ok(contactLines.includes("FN:" + escaped));
  assert.ok(contactLines.includes("ORG:" + escaped));
  assert.ok(contactLines.includes("TITLE:" + escaped));
  assert.ok(contactLines.includes("TEL;TYPE=work,voice:" + escaped));
});
