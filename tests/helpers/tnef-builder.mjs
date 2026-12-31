/**
 * Synthetic TNEF / MAPI / RTF byte-stream builder for the test suite.
 *
 * Why this exists
 * ---------------
 * The suite never checks in opaque binary fixtures. Instead, each test
 * describes the TNEF structure it needs in code and this module serialises it
 * to bytes. That keeps the tests small, reviewable, offline, and free of
 * third-party (GPL) sample files. See tests/README.md for the full workflow.
 *
 * TNEF container produced by `buildTnef()`:
 *
 *   offset  size  field
 *   0       4     signature 0x223e9f78
 *   4       2     key (arbitrary, usually 0)
 *   6       ...   zero or more attributes
 *
 * Each attribute produced by `tnefAttribute()`:
 *
 *   offset  size  field
 *   0       1     level (LVL_MESSAGE 0x1 or LVL_ATTACHMENT 0x2)
 *   1       2     name  (TNEF_ATTR.*)
 *   3       2     type  (TNEF_TYPE.*)
 *   5       4     payload length, little-endian
 *   9       N     payload
 *   9+N     2     checksum = sum(payload bytes) & 0xffff
 *
 * MAPI properties produced by `buildMapi()` + the `mapi*Property()` helpers:
 *
 *   0       4     number of properties
 *   ...           each property: type (2), name (2), then a type-specific payload
 *
 * A property name with GUID_EXISTS_FLAG (0x8000) set is followed by a 16-byte
 * GUID, a 4-byte name count, and then either that many length-prefixed names or
 * a single 4-byte numeric name. Multi-valued properties set MULTI_VALUE_FLAG
 * (0x1000) on the type and prefix their values with a count.
 *
 * Helpers are intentionally small and scenario-specific: add one only when a
 * test actually needs it, and prefer building the precise bytes a case asserts
 * over a general-purpose generator. All integers are little-endian unless
 * noted.
 *
 * The layouts follow the Microsoft Open Specifications ([MS-OXTNEF],
 * [MS-OXCDATA], [MS-OXRTFCP]); see the "Sources and references" section of
 * tests/README.md for links.
 */

export const LVL_MESSAGE = 0x1;
export const LVL_ATTACHMENT = 0x2;

export const TNEF_TYPE = {
  TRIPLES: 0x0000,
  STRING: 0x0001,
  TEXT: 0x0002,
  DATE: 0x0003,
  SHORT: 0x0004,
  LONG: 0x0005,
  BYTE: 0x0006,
  WORD: 0x0007,
  DWORD: 0x0008,
};

export const TNEF_ATTR = {
  MESSAGE_CLASS: 0x8008,
  BODY: 0x800c,
  ATTACH_DATA: 0x800f,
  ATTACH_TITLE: 0x8010,
  ATTACH_MODIFY_DATE: 0x8013,
  ATTACH_REND_DATA: 0x9002,
  MAPI_PROPS: 0x9003,
  ATTACHMENT: 0x9005,
  OEM_CODEPAGE: 0x9007,
};

export const MAPI_PROP = {
  MESSAGE_CLASS: 0x001a,
  SUBJECT: 0x0037,
  START_DATE: 0x0060,
  END_DATE: 0x0061,
  CONVERSATION_TOPIC: 0x0070,
  SENDER_NAME: 0x0c1a,
  SENDER_SEARCH_KEY: 0x0c1d,
  SENDER_EMAIL_ADDRESS: 0x0c1f,
  RTF_COMPRESSED: 0x1009,
  BODY_HTML: 0x1013,
  COMPANY_NAME: 0x3a16,
  TITLE: 0x3a17,
  CONTACT_BUSINESS_PHONE: 0x3a08,
  CONTACT_HOME_PHONE: 0x3a09,
  CONTACT_PRIMARY_PHONE: 0x3a1a,
  CONTACT_BUSINESS_PHONE_2: 0x3a1b,
  CONTACT_MOBILE_PHONE: 0x3a1c,
  CONTACT_OTHER_PHONE: 0x3a1f,
  CONTACT_BUSINESS_FAX: 0x3a24,
  APPOINTMENT_LOCATION: 0x8208,
  APPOINTMENT_ALL_DAY: 0x8215,
  APPOINTMENT_RECUR: 0x8216,
  APPOINTMENT_REQUIRED_ATTENDEES: 0x823b,
  APPOINTMENT_OPTIONAL_ATTENDEES: 0x823c,
  ATTACH_LONG_FILENAME: 0x3707,
  ATTACH_MIME_TAG: 0x370e,
  ATTACH_DATA_OBJ: 0x3701,
  ATTACH_METHOD: 0x3705,
};

// IID_IMessage; an embedded message's PidTagAttachDataObject value starts with it.
export const IID_IMESSAGE = [
  0x07, 0x03, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00,
  0xc0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46,
];

export const MAPI_TYPE = {
  NULL: 0x0001,
  SHORT: 0x0002,
  INT: 0x0003,
  FLOAT: 0x0004,
  DOUBLE: 0x0005,
  CURRENCY: 0x0006,
  APPTIME: 0x0007,
  ERROR: 0x000a,
  BOOLEAN: 0x000b,
  OBJECT: 0x000d,
  INT64: 0x0014,
  STRING: 0x001e,
  UNICODE_STRING: 0x001f,
  SYSTIME: 0x0040,
  CLSID: 0x0048,
  BINARY: 0x0102,
};

const MAPI_MULTI_VALUE_FLAG = 0x1000;
const MAPI_GUID_EXISTS_FLAG = 0x8000;
const FILETIME_EPOCH_DIFF = 0x019db1ded53e8000n;

export const PSETID_APPOINTMENT = {
  data1: 0x00062002,
  data2: 0,
  data3: 0,
  data4: [0xc0, 0, 0, 0, 0, 0, 0, 0x46],
};

function uint16(value) {
  return [value & 0xff, (value >>> 8) & 0xff];
}

function uint32(value) {
  return [
    value & 0xff,
    (value >>> 8) & 0xff,
    (value >>> 16) & 0xff,
    (value >>> 24) & 0xff,
  ];
}

export function latin1(text) {
  return Array.from(Buffer.from(text, "latin1"));
}

function utf16le(text) {
  return Array.from(Buffer.from(text, "utf16le"));
}

function uint64(value) {
  const big = BigInt(value);
  return Array.from({ length: 8 }, (_, index) =>
    Number((big >> BigInt(index * 8)) & 0xffn),
  );
}

function floatBytes(value, size) {
  const buffer = new ArrayBuffer(size);
  const view = new DataView(buffer);
  if (size === 4) {
    view.setFloat32(0, value, true);
  } else {
    view.setFloat64(0, value, true);
  }
  return Array.from(new Uint8Array(buffer));
}

function guidBytes(guid) {
  return [
    ...uint32(guid.data1),
    ...uint16(guid.data2),
    ...uint16(guid.data3),
    ...Array.from(guid.data4),
  ];
}

function toBytes(data) {
  if (typeof data === "string") {
    return latin1(data);
  }
  return Array.from(data);
}

function padTo4(bytes) {
  const padded = [...bytes];
  while (padded.length % 4 !== 0) {
    padded.push(0);
  }
  return padded;
}

export function tnefAttribute(level, name, type, data = []) {
  const payload = toBytes(data);
  const checksum = payload.reduce((sum, byte) => sum + byte, 0) & 0xffff;

  return new Uint8Array([
    level,
    ...uint16(name),
    ...uint16(type),
    ...uint32(payload.length),
    ...payload,
    ...uint16(checksum),
  ]);
}

export function buildTnef(attributes = [], { key = 0 } = {}) {
  const bytes = [
    ...uint32(0x223e9f78),
    ...uint16(key),
  ];

  for (const attribute of attributes) {
    bytes.push(...attribute);
  }

  return new Uint8Array(bytes);
}

export function codepageAttribute(codePage) {
  return tnefAttribute(
    LVL_MESSAGE,
    TNEF_ATTR.OEM_CODEPAGE,
    TNEF_TYPE.DWORD,
    uint32(codePage),
  );
}

export function attachmentDateAttribute({
  year,
  month,
  day,
  hour,
  minute,
  second,
  dayOfWeek = 0,
}) {
  return tnefAttribute(
    LVL_ATTACHMENT,
    TNEF_ATTR.ATTACH_MODIFY_DATE,
    TNEF_TYPE.DATE,
    [
      ...uint16(year),
      ...uint16(month),
      ...uint16(day),
      ...uint16(hour),
      ...uint16(minute),
      ...uint16(second),
      ...uint16(dayOfWeek),
    ],
  );
}

export function textBodyAttribute(text) {
  return tnefAttribute(
    LVL_MESSAGE,
    TNEF_ATTR.BODY,
    TNEF_TYPE.TEXT,
    latin1(text),
  );
}

export function messageClassAttribute(text) {
  return tnefAttribute(
    LVL_MESSAGE,
    TNEF_ATTR.MESSAGE_CLASS,
    TNEF_TYPE.STRING,
    latin1(text),
  );
}

const RTF_PREBUF =
  "{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx";

function rtfCrc(bytes) {
  let crc = 0;
  for (const byte of bytes) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) {
      crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1));
    }
  }
  return crc >>> 0;
}

function rtfHeader(compressedSize, rawSize, magic, checksum, contents) {
  return [
    ...uint32(compressedSize + 12),
    ...uint32(rawSize),
    ...uint32(magic),
    ...uint32(checksum),
    ...contents,
  ];
}

export function rtfUncompressedData(input) {
  const raw = toBytes(input);
  return rtfHeader(raw.length, raw.length, 0x414c454d, 0, raw);
}

function compressRtf(raw) {
  const prebuf = latin1(RTF_PREBUF);
  const dictionary = new Uint8Array(4096);
  dictionary.set(prebuf, 0);
  let writePos = prebuf.length;
  let historyLength = prebuf.length;
  let inputPos = 0;
  const tokens = [];

  while (inputPos < raw.length) {
    const maxLength = Math.min(17, raw.length - inputPos);
    let bestOffset = 0;
    let bestLength = 0;

    if (maxLength >= 2) {
      for (let offset = 0; offset < 4096; offset++) {
        const distance = (writePos - offset + 4096) & 0xfff;
        if (distance === 0 || distance > Math.min(historyLength, 4096)) {
          continue;
        }
        const limit = Math.min(maxLength, distance);
        if (limit <= bestLength) {
          continue;
        }
        if (
          dictionary[offset] !== raw[inputPos] ||
          dictionary[(offset + 1) & 0xfff] !== raw[inputPos + 1]
        ) {
          continue;
        }
        let length = 2;
        while (
          length < limit &&
          dictionary[(offset + length) & 0xfff] === raw[inputPos + length]
        ) {
          length++;
        }
        if (length > bestLength) {
          bestOffset = offset;
          bestLength = length;
          if (bestLength === maxLength) {
            break;
          }
        }
      }
    }

    if (bestLength >= 2) {
      tokens.push({ type: "reference", offset: bestOffset, length: bestLength });
      for (let i = 0; i < bestLength; i++) {
        dictionary[writePos] = raw[inputPos + i];
        writePos = (writePos + 1) & 0xfff;
        historyLength++;
      }
      inputPos += bestLength;
    } else {
      tokens.push({ type: "literal", value: raw[inputPos] });
      dictionary[writePos] = raw[inputPos];
      writePos = (writePos + 1) & 0xfff;
      historyLength++;
      inputPos++;
    }
  }

  tokens.push({ type: "reference", offset: writePos, length: 0 });
  const contents = [];
  for (let start = 0; start < tokens.length; start += 8) {
    let control = 0;
    const encoded = [];
    const run = tokens.slice(start, start + 8);
    for (let i = 0; i < run.length; i++) {
      const token = run[i];
      if (token.type === "literal") {
        encoded.push(token.value);
      } else {
        control |= 1 << i;
        const lengthBits = (token.length - 2) & 0x0f;
        encoded.push(token.offset >> 4, ((token.offset & 0x0f) << 4) | lengthBits);
      }
    }
    contents.push(control, ...encoded);
  }

  return contents;
}

export function rtfCompressedData(input) {
  const raw = toBytes(input);
  const contents = compressRtf(raw);
  return rtfHeader(
    contents.length,
    raw.length,
    0x75465a4c,
    rtfCrc(contents),
    contents,
  );
}

function propertyHeader(name, type) {
  return [...uint16(type), ...uint16(name)];
}

function mapiScalarPayload(type, value) {
  switch (type) {
    case MAPI_TYPE.NULL:
      return [];
    case MAPI_TYPE.SHORT:
    case MAPI_TYPE.BOOLEAN:
      return [...uint16(value), 0, 0];
    case MAPI_TYPE.INT:
    case MAPI_TYPE.ERROR:
      return uint32(value);
    case MAPI_TYPE.FLOAT:
      return floatBytes(value, 4);
    case MAPI_TYPE.DOUBLE:
    case MAPI_TYPE.CURRENCY:
      return floatBytes(value, 8);
    case MAPI_TYPE.INT64:
      return uint64(value);
    case MAPI_TYPE.APPTIME:
    case MAPI_TYPE.SYSTIME: {
      const filetime = BigInt(value.getTime()) * 10000n + FILETIME_EPOCH_DIFF;
      return uint64(filetime);
    }
    case MAPI_TYPE.CLSID:
      return guidBytes(value);
    default:
      throw new Error(`Unsupported MAPI scalar type: 0x${type.toString(16)}`);
  }
}

export function mapiScalarProperty(name, type, value) {
  return [
    ...propertyHeader(name, type),
    ...mapiScalarPayload(type, value),
  ];
}

function namedPropertyHeader(name, type, { guid, names = [], numericName = name } = {}) {
  const bytes = [
    ...propertyHeader(name | MAPI_GUID_EXISTS_FLAG, type),
    ...guidBytes(guid),
    ...uint32(names.length),
  ];

  if (names.length > 0) {
    for (const namedProperty of names) {
      const encoded = latin1(namedProperty);
      bytes.push(...uint32(encoded.length), ...padTo4(encoded));
    }
  } else {
    bytes.push(...uint32(numericName));
  }

  return bytes;
}

export function mapiNamedScalarProperty(
  name,
  type,
  value,
  options = {},
) {
  const bytes = namedPropertyHeader(name, type, options);
  bytes.push(...mapiScalarPayload(type, value));
  return bytes;
}

export function mapiNamedStringProperty(
  name,
  value,
  { unicode = false, ...options } = {},
) {
  const type = unicode ? MAPI_TYPE.UNICODE_STRING : MAPI_TYPE.STRING;
  const bytes = namedPropertyHeader(name, type, options);
  const raw = unicode ? utf16le(`${value}\0`) : latin1(`${value}\0`);
  bytes.push(...uint32(1), ...uint32(raw.length), ...padTo4(raw));
  return bytes;
}

export function mapiNamedBinaryProperty(name, value, options = {}) {
  const bytes = namedPropertyHeader(name, MAPI_TYPE.BINARY, options);
  const raw = toBytes(value);
  bytes.push(...uint32(1), ...uint32(raw.length), ...padTo4(raw));
  return bytes;
}

export function mapiBinaryProperty(name, value, type = MAPI_TYPE.BINARY) {
  const raw = toBytes(value);
  return [
    ...propertyHeader(name, type),
    ...uint32(1),
    ...uint32(raw.length),
    ...padTo4(raw),
  ];
}

export function mapiStringProperty(name, value, { unicode = false } = {}) {
  const type = unicode ? MAPI_TYPE.UNICODE_STRING : MAPI_TYPE.STRING;
  const raw = unicode ? utf16le(`${value}\0`) : latin1(`${value}\0`);
  return [
    ...propertyHeader(name, type),
    ...uint32(1),
    ...uint32(raw.length),
    ...padTo4(raw),
  ];
}

export function mapiMultiStringProperty(
  name,
  values,
  { unicode = false } = {},
) {
  const baseType = unicode ? MAPI_TYPE.UNICODE_STRING : MAPI_TYPE.STRING;
  const bytes = [
    ...propertyHeader(name, baseType | MAPI_MULTI_VALUE_FLAG),
    ...uint32(values.length),
  ];

  for (const value of values) {
    const raw = unicode ? utf16le(`${value}\0`) : latin1(`${value}\0`);
    bytes.push(...uint32(raw.length), ...padTo4(raw));
  }

  return bytes;
}

export function buildMapi(properties = []) {
  const bytes = [...uint32(properties.length)];
  for (const property of properties) {
    bytes.push(...property);
  }
  return bytes;
}

export function mapiPropsAttribute(properties = []) {
  return tnefAttribute(
    LVL_MESSAGE,
    TNEF_ATTR.MAPI_PROPS,
    TNEF_TYPE.BYTE,
    buildMapi(properties),
  );
}

export function minutesFrom1601(date) {
  return Math.round(date.getTime() / 60000 + 11644473600 / 60);
}

export function appointmentRecurrence({
  frequency,
  patternType,
  dayBits = 0,
  period = 1,
  endType,
  occurrenceCount = 0,
  firstDateTime,
  firstDOW = 0,
  deletedInstanceDates = [],
  modifiedInstanceDates = [],
  startDate,
  endDate,
}) {
  if (patternType !== 0x0000 && patternType !== 0x0001) {
    throw new Error(`Unsupported recurrence pattern type: 0x${patternType.toString(16)}`);
  }

  const bytes = [
    ...uint16(0x3004),
    ...uint16(0x3004),
    ...uint16(frequency),
    ...uint16(patternType),
    ...uint16(0),
    ...uint32(firstDateTime ?? minutesFrom1601(startDate)),
    ...uint32(period),
    ...uint32(0),
  ];

  if (patternType === 0x0001) {
    bytes.push(...uint32(dayBits));
  }

  bytes.push(...uint32(endType), ...uint32(occurrenceCount), ...uint32(firstDOW));
  bytes.push(...uint32(deletedInstanceDates.length));
  for (const date of deletedInstanceDates) {
    bytes.push(...uint32(minutesFrom1601(date)));
  }
  bytes.push(...uint32(modifiedInstanceDates.length));
  for (const date of modifiedInstanceDates) {
    bytes.push(...uint32(minutesFrom1601(date)));
  }
  bytes.push(
    ...uint32(minutesFrom1601(startDate)),
    ...uint32(minutesFrom1601(endDate)),
  );
  return bytes;
}

export function attachmentAttributes({
  filename,
  filenameBytes,
  data = [],
  includeFilename = true,
  longFilename,
  longFilenameBytes,
  mimeType,
} = {}) {
  const attributes = [
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_REND_DATA,
      TNEF_TYPE.BYTE,
      [0],
    ),
  ];

  const mapiProperties = [];
  if (longFilename) {
    mapiProperties.push(
      mapiStringProperty(MAPI_PROP.ATTACH_LONG_FILENAME, longFilename, {
        unicode: true,
      }),
    );
  } else if (longFilenameBytes) {
    // 8-bit (PT_STRING8) variant: raw OEM codepage bytes plus the terminator.
    mapiProperties.push(
      mapiBinaryProperty(
        MAPI_PROP.ATTACH_LONG_FILENAME,
        [...longFilenameBytes, 0],
        MAPI_TYPE.STRING,
      ),
    );
  }
  if (mimeType) {
    mapiProperties.push(
      mapiStringProperty(MAPI_PROP.ATTACH_MIME_TAG, mimeType),
    );
  }
  if (mapiProperties.length > 0) {
    attributes.push(
      tnefAttribute(
        LVL_ATTACHMENT,
        TNEF_ATTR.ATTACHMENT,
        TNEF_TYPE.BYTE,
        buildMapi(mapiProperties),
      ),
    );
  }

  if (includeFilename && !longFilename && !longFilenameBytes) {
    const bytes = filenameBytes ?? (filename ? latin1(filename) : []);
    attributes.push(
      tnefAttribute(
        LVL_ATTACHMENT,
        TNEF_ATTR.ATTACH_TITLE,
        TNEF_TYPE.STRING,
        bytes,
      ),
    );
  }

  attributes.push(
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_DATA,
      TNEF_TYPE.BYTE,
      data,
    ),
  );

  return attributes;
}

// Builds an attachment in the attribute order Outlook uses for rich (HTML/RTF)
// messages: RendData, then the 8-bit Title, then the Data, then the MAPI
// property block (AttachLongFilename) last, as [MS-OXTNEF] requires. This
// exercises the filename de-duplication path where the long filename is munged
// after AttachData has already been seen. Outlook writes the same string to
// both the title and the long filename, which is what exposes the bug fixed in
// tnef_parse(): an attachment must not collide with its own interim name.
export function richAttachmentAttributes({ filename, data = [] }) {
  return [
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_REND_DATA,
      TNEF_TYPE.BYTE,
      [0],
    ),
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_TITLE,
      TNEF_TYPE.STRING,
      latin1(filename),
    ),
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_DATA,
      TNEF_TYPE.BYTE,
      data,
    ),
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACHMENT,
      TNEF_TYPE.BYTE,
      buildMapi([
        mapiStringProperty(MAPI_PROP.ATTACH_LONG_FILENAME, filename, {
          unicode: true,
        }),
      ]),
    ),
  ];
}

// Builds an attachment that carries an embedded message. The embedded message
// is a PidTagAttachDataObject (0x3701) whose value is an IID_IMessage GUID
// followed by a nested TNEF stream, and/or a PidTagAttachMethod (0x3705) of 5
// (ATTACH_EMBEDDED_MSG) ([MS-OXTNEF] 2.2.3.8, 2.1.3.4). There is no
// attAttachData attribute: the payload lives in the attAttachment property
// block. Used to exercise LookOut's embedded-message naming/typing (#96).
export function embeddedMessageAttributes({
  filename,
  data = [],
  attachMethod = 5,
} = {}) {
  const attributes = [
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACH_REND_DATA,
      TNEF_TYPE.BYTE,
      [0],
    ),
  ];

  if (filename) {
    attributes.push(
      tnefAttribute(
        LVL_ATTACHMENT,
        TNEF_ATTR.ATTACH_TITLE,
        TNEF_TYPE.STRING,
        latin1(filename),
      ),
    );
  }

  const mapiProperties = [];
  if (attachMethod !== null && attachMethod !== undefined) {
    mapiProperties.push(
      mapiScalarProperty(MAPI_PROP.ATTACH_METHOD, MAPI_TYPE.SHORT, attachMethod),
    );
  }
  mapiProperties.push(
    mapiBinaryProperty(MAPI_PROP.ATTACH_DATA_OBJ, data, MAPI_TYPE.OBJECT),
  );

  attributes.push(
    tnefAttribute(
      LVL_ATTACHMENT,
      TNEF_ATTR.ATTACHMENT,
      TNEF_TYPE.BYTE,
      buildMapi(mapiProperties),
    ),
  );

  return attributes;
}
