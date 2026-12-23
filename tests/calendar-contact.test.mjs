import test from "node:test";
import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import {
  buildTnef,
  MAPI_PROP,
  MAPI_TYPE,
  mapiNamedStringProperty,
  mapiPropsAttribute,
  mapiScalarProperty,
  mapiStringProperty,
  messageClassAttribute,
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
