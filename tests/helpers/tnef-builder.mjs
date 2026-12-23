export const LVL_MESSAGE = 0x1;
const LVL_ATTACHMENT = 0x2;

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
  SUBJECT: 0x0037,
  BODY_HTML: 0x1013,
  ATTACH_LONG_FILENAME: 0x3707,
  ATTACH_MIME_TAG: 0x370e,
};

const MAPI_TYPE = {
  STRING: 0x001e,
  UNICODE_STRING: 0x001f,
};

const MAPI_MULTI_VALUE_FLAG = 0x1000;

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

function propertyHeader(name, type) {
  return [...uint16(type), ...uint16(name)];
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

export function attachmentAttributes({
  filename,
  filenameBytes,
  data = [],
  includeFilename = true,
  longFilename,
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

  if (includeFilename && !longFilename) {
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
