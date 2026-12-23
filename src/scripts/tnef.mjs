/*
 * File: tnef.js
 *   Extract files and metadata TNEF/MAPI format
 *
 * Copyright (C) 2007 Aron Rubin <arubin@atl.lmco.com>
 *
 *
 * About:
 *   scans tnef file and extracts all attachments and decodable metadata.
 *   Attachments are written to their original file-names if possible.
 *   Calendaring and contact data is transcoded to standards formats.
 */

var prefs;

var LVL_MESSAGE = 0x1;
var LVL_ATTACHMENT = 0x2;

// ---------- Tnef Types ----------

var TNEF_TRIPLES = 0x0000; //   triples
var TNEF_STRING = 0x0001; //   string
var TNEF_TEXT = 0x0002; //   text
var TNEF_DATE = 0x0003; //   date
var TNEF_SHORT = 0x0004; //   short
var TNEF_LONG = 0x0005; //   long
var TNEF_BYTE = 0x0006; //   byte
var TNEF_WORD = 0x0007; //   word
var TNEF_DWORD = 0x0008; //   dword
var TNEF_TYPE_MAX = 0x0009; //   max

function tnef_attr_type_to_string(attr_type) {
  switch (attr_type) {
    case TNEF_TRIPLES: return "TRIPLES";
    case TNEF_STRING: return "STRING";
    case TNEF_TEXT: return "TEXT";
    case TNEF_DATE: return "DATE";
    case TNEF_SHORT: return "SHORT";
    case TNEF_LONG: return "LONG";
    case TNEF_BYTE: return "BYTE";
    case TNEF_WORD: return "WORD";
    case TNEF_DWORD: return "DWORD";
    default: return ("0x" + to_hex(attr_type, 2));
  }
}

// ---------- Tnef Names -----------

// names of all attributes found in TNEF file
var TNEF_ATTR_OWNER = 0x0000; //  Owner
var TNEF_ATTR_SENTFOR = 0x0001; //  Sent For
var TNEF_ATTR_DELEGATE = 0x0002; //  Delegate
var TNEF_ATTR_DATE_START = 0x0006; //  Date Start
var TNEF_ATTR_DATE_END = 0x0007; //  Date End
var TNEF_ATTR_APPT_ID_OWNER = 0x0008; //  Owner Appointment ID
var TNEF_ATTR_REQUEST_RESP = 0x0009; //  Response Requested.
var TNEF_ATTR_FROM = 0x8000; //  From
var TNEF_ATTR_SUBJECT = 0x8004; //  Subject
var TNEF_ATTR_DATE_SENT = 0x8005; //  Date Sent
var TNEF_ATTR_DATE_RECD = 0x8006; //  Date Received
var TNEF_ATTR_MESSAGE_STATUS = 0x8007; //  Message Status
var TNEF_ATTR_MESSAGE_CLASS = 0x8008; //  Message Class
var TNEF_ATTR_MESSAGE_ID = 0x8009; //  Message ID
var TNEF_ATTR_PARENT_ID = 0x800a; //  Parent ID
var TNEF_ATTR_CONVERSATION_ID = 0x800b; //  Conversation ID
var TNEF_ATTR_BODY = 0x800c; //  Body
var TNEF_ATTR_PRIORITY = 0x800d; //  Priority
var TNEF_ATTR_ATTACH_DATA = 0x800f; //  Attachment Data
var TNEF_ATTR_ATTACH_TITLE = 0x8010; //  Attachment File Name
var TNEF_ATTR_ATTACH_METAFILE = 0x8011; //  Attachment Meta File
var TNEF_ATTR_ATTACH_CREATE_DATE = 0x8012; //  Attachment Creation Date
var TNEF_ATTR_ATTACH_MODIFY_DATE = 0x8013; //  Attachment Modification Date
var TNEF_ATTR_DATE_MODIFY = 0x8020; //  Date Modified
var TNEF_ATTR_ATTACH_TRANSPORT_FILENAME = 0x9001; //  Attachment Transport Filename
var TNEF_ATTR_ATTACH_REND_DATA = 0x9002; //  Attachment Rendering Data
var TNEF_ATTR_MAPI_PROPS = 0x9003; //  MAPI Properties
var TNEF_ATTR_RECIPTABLE = 0x9004; //  Recipients
var TNEF_ATTR_ATTACHMENT = 0x9005; //  Attachment
var TNEF_ATTR_TNEF_VERSION = 0x9006; //  TNEF Version
var TNEF_ATTR_OEM_CODEPAGE = 0x9007; //  OEM Codepage
var TNEF_ATTR_ORIGNINAL_MESSAGE_CLASS = 0x9008; //  Original Message Class

function tnef_attr_name_to_string(attr_name) {
  switch (attr_name) {
    case TNEF_ATTR_OWNER: return "OWNER";
    case TNEF_ATTR_SENTFOR: return "SENTFOR";
    case TNEF_ATTR_DELEGATE: return "DELEGATE";
    case TNEF_ATTR_DATE_START: return "DATE_START";
    case TNEF_ATTR_DATE_END: return "DATE_END";
    case TNEF_ATTR_APPT_ID_OWNER: return "APPT_ID_OWNER";
    case TNEF_ATTR_REQUEST_RESP: return "REQUEST_RESP";
    case TNEF_ATTR_FROM: return "FROM";
    case TNEF_ATTR_SUBJECT: return "SUBJECT";
    case TNEF_ATTR_DATE_SENT: return "DATE_SENT";
    case TNEF_ATTR_DATE_RECD: return "DATE_RECD";
    case TNEF_ATTR_MESSAGE_STATUS: return "MESSAGE_STATUS";
    case TNEF_ATTR_MESSAGE_CLASS: return "MESSAGE_CLASS";
    case TNEF_ATTR_MESSAGE_ID: return "MESSAGE_ID";
    case TNEF_ATTR_PARENT_ID: return "PARENT_ID";
    case TNEF_ATTR_CONVERSATION_ID: return "CONVERSATION_ID";
    case TNEF_ATTR_BODY: return "BODY";
    case TNEF_ATTR_PRIORITY: return "PRIORITY";
    case TNEF_ATTR_ATTACH_DATA: return "ATTACH_DATA";
    case TNEF_ATTR_ATTACH_TITLE: return "ATTACH_TITLE";
    case TNEF_ATTR_ATTACH_METAFILE: return "ATTACH_METAFILE";
    case TNEF_ATTR_ATTACH_CREATE_DATE: return "ATTACH_CREATE_DATE";
    case TNEF_ATTR_ATTACH_MODIFY_DATE: return "ATTACH_MODIFY_DATE";
    case TNEF_ATTR_DATE_MODIFY: return "DATE_MODIFY";
    case TNEF_ATTR_ATTACH_TRANSPORT_FILENAME: return "ATTACH_TRANSPORT_FILENAME";
    case TNEF_ATTR_ATTACH_REND_DATA: return "ATTACH_REND_DATA";
    case TNEF_ATTR_MAPI_PROPS: return "MAPI_PROPS";
    case TNEF_ATTR_RECIPTABLE: return "RECIPTABLE";
    case TNEF_ATTR_ATTACHMENT: return "ATTACHMENT";
    case TNEF_ATTR_TNEF_VERSION: return "TNEF_VERSION";
    case TNEF_ATTR_OEM_CODEPAGE: return "OEM_CODEPAGE";
    case TNEF_ATTR_ORIGNINAL_MESSAGE_CLASS: return "ORIGNINAL_MESSAGE_CLASS";

    default: return ("0x" + to_hex(attr_name, 2));
  }
}


// ---------- Util ----------

function assert(condition) {
  if (!condition)
    tnef_log_msg("Assertion failed", 5);
}

function tnef_log_msg(msg, level) {
  if ((level == null ? 9 : level) <= prefs["debug_level"]) {
    console.log(msg);
  }
}

// these routines (GETXX) deal with both endian and aggregation

function GETINT64(p, i) {
  if (arguments.length < 2)
    i = 0;

  var val = 0;

  if (typeof (p) == "string") {
    for (var j = 7; j >= 0; j--)
      val = val * 256 + p.charCodeAt(i + j);
  } else {
    for (var j = 7; j >= 0; j--)
      val = val * 256 + p[i + j];
  }
  return (val);
}

function GETINT32(p, i) {
  if (arguments.length < 2)
    i = 0;
  if (typeof (p) == "string")
    return (((p.charCodeAt(i + 3) * 256 + p.charCodeAt(i + 2)) * 256 + p.charCodeAt(i + 1)) * 256 + p.charCodeAt(i));
  else
    return (((p[i + 3] * 256 + p[i + 2]) * 256 + p[i + 1]) * 256 + p[i]);
}

function GETINT16(p, i) {
  if (arguments.length < 2)
    i = 0;
  if (typeof (p) == "string")
    return (p.charCodeAt(i) + p.charCodeAt(i + 1) * 256);
  else
    return (p[i] + p[i + 1] * 256);
}

function GETUTF16(p, i, num_chars) {
  var utf16_str = "";

  if (arguments.length < 2)
    i = 0;
  if (arguments.length < 3 || num_chars < 1)
    num_chars = 1;
  if (typeof (p) == "string") {
    while (num_chars--) {
      utf16_str += String.fromCharCode(p.charCodeAt(i) + p.charCodeAt(i + 1) * 256);
      i += 2;
    }
  } else {
    while (num_chars--) {
      utf16_str += String.fromCharCode(p[i] + p[i + 1] * 256);
      i += 2;
    }
  }

  return (utf16_str);
}


function ntoa_pad(x, len, pad) {
  var str = "" + x;

  if (arguments.length < 3 || pad.length < 1)
    pad = "0";
  if (pad.length > 1)
    pad = pad[0];

  while (str.length < len)
    str = pad + str;
  return (str);
}


function to_hex(x, len) {
  var range = "0123456789abcdef";
  var tmp = Math.floor(x);
  var hex = "";

  len = len * 2;

  while ((!len && tmp) || len) {
    hex = range[tmp & 0x0f] + hex;
    tmp = Math.floor(tmp / 16);
    if (len)
      len--;
  }

  return (hex);
}


function GETFLOATBYTES(p, i, length) {
  var bytes = new Uint8Array(length);
  for (var j = 0; j < length; j++) {
    bytes[j] = typeof (p) == "string" ? p.charCodeAt(i + j) & 0xff : p[i + j] & 0xff;
  }
  return bytes;
}

function GETFLT32(p, i) {
  if (arguments.length < 2)
    i = 0;
  return new DataView(GETFLOATBYTES(p, i, 4).buffer).getFloat32(0, true);
}


function GETDBL64(p, i) {
  if (arguments.length < 2)
    i = 0;
  return new DataView(GETFLOATBYTES(p, i, 8).buffer).getFloat64(0, true);
}


function tnef_base64_encode(str) {
  var data = "", chr1, chr2, chr3, enc1, enc2, enc3, enc4, i = 0;
  const key_str = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=";

  do {
    chr1 = str.charCodeAt(i++);
    chr2 = str.charCodeAt(i++);
    chr3 = str.charCodeAt(i++);
    enc1 = chr1 >> 2;
    enc2 = ((chr1 & 3) << 4) | (chr2 >> 4);
    enc3 = ((chr2 & 15) << 2) | (chr3 >> 6);
    enc4 = chr3 & 63;
    if (isNaN(chr2)) {
      enc3 = enc4 = 64;
    } else if (isNaN(chr3)) {
      enc4 = 64;
    }
    data += key_str.charAt(enc1) + key_str.charAt(enc2) + key_str.charAt(enc3) + key_str.charAt(enc4);
  } while (i < str.length);

  return data;
}

// ---------- File Record ----------

function TnefFile(pkg) {
  this.pkg = pkg;
}
TnefFile.prototype = {
  pkg: null,
  name: null,
  len: 0,
  data: null,
  date: Date(),
  mime_type: null,
  position: 0
}

function tnef_file_name_used(fname, files) {
  var i = 0;

  if (!files)
    return (0);

  for (i = 0; i < files.length; i++) {
    var existing = typeof files[i] == "string" ? files[i] : files[i]?.name;
    if (existing == fname)
      return (1);
  }
  return (0);
}

// Converts OEM Code Page number to charset
// - Windows Code Pages: http://msdn.microsoft.com/en-us/goglobal/bb964654.aspx
// - Gecko Supported Charsets: https://developer.mozilla.org/en/Character_Sets_Supported_by_Gecko
function tnef_codepage_to_charset(cp) {
  switch (cp) {
    case 874: return "TIS-620";      // Thai
    case 932: return "SHIFT-JIS";    // Japanese
    case 936: return "GBK";          // Simplified Chinese
    case 949: return "EUC-KR";       // Korean
    case 950: return "BIG5";         // Traditional Chinese
    case 1250: return "WINDOWS-1250"; // Latin
    case 1251: return "WINDOWS-1251"; // Cyrillic
    case 1252: return "WINDOWS-1252"; // Western
    case 1253: return "WINDOWS-1253"; // Greek
    case 1254: return "WINDOWS-1254"; // Turkish
    case 1255: return "WINDOWS-1255"; // Hebrew
    case 1256: return "WINDOWS-1256"; // Arabic
    case 1257: return "WINDOWS-1257"; // Baltic
    case 1258: return "WINDOWS-1258"; // Vietnam
    default: return null;
  }
}

function tnef_file_munge_fname(fname, files, code_page) {
  var file = null;
  var count = 0;

  // If we were not given a filename make one up
  if (!fname || fname.length == 0) {
    //debug_print( "No file name specified, using default.\n" );
    fname = "tnef-part-";
    do {
      file = fname + count;
      count++;
    } while (tnef_file_name_used(file, files));
  } else if (prefs["disable_filename_character_set"]) {
    file = fname;
  } else {
    let charset = tnef_codepage_to_charset(code_page);
    tnef_log_msg("Lookout: convert file name from charset: " + charset, 7);
    if (charset != null) {
      try {
        let decoder = new TextDecoder(charset);
        var fname2 = decoder.decode(new Uint8Array(fname.split('').map(function (cur_char) { return cur_char.charCodeAt(0); })));
        try {
          decodeURIComponent(escape(fname2));
        } catch (e) {
          fname = fname2;
        }
      } catch (e) {
        tnef_log_msg("Lookout: failed to convert file name from charset: " + charset + e, 4);
      }
    }
    file = fname;
    while (tnef_file_name_used(file, files)) {
      file = fname + count;
      count++;
    }
  }

  return (file.split("\0").join(''));
}

// MIME types for the attachments most common in emails, used when the TNEF part
// carries no (or only a generic) MIME tag. Kept intentionally small.
var MIME_BY_EXTENSION = {
  pdf: "application/pdf",
  txt: "text/plain",
  text: "text/plain",
  html: "text/html",
  htm: "text/html",
  csv: "text/csv",
  rtf: "application/rtf",
  ics: "text/calendar",
  vcf: "text/vcard",
  zip: "application/zip",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  png: "image/png",
  gif: "image/gif",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  doc: "application/msword",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  xls: "application/vnd.ms-excel",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  ppt: "application/vnd.ms-powerpoint",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  eml: "message/rfc822",
  msg: "application/vnd.ms-outlook",
};

// IID_IMessage; the data of an embedded message (PidTagAttachDataObject) starts
// with it, followed by a nested TNEF stream ([MS-OXTNEF] 2.1.3.4).
var IID_IMESSAGE = [0x07, 0x03, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00,
  0xC0, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x46];

function tnef_file_extension(name) {
  if (!name)
    return "";
  var dot = name.lastIndexOf(".");
  if (dot < 0 || dot === name.length - 1)
    return "";
  return name.slice(dot + 1).toLowerCase();
}

// Keep a real MIME type; otherwise derive one from the file extension. A
// generic type is also replaced when the extension is known.
function tnef_resolve_content_type(mime_type, name) {
  var type = ("" + (mime_type || "")).toLowerCase().split(";")[0].trim();
  if (type && type != "application/octet-stream" && type != "application/binary")
    return (mime_type);

  var known = MIME_BY_EXTENSION[tnef_file_extension(name)];
  return (known ? known : mime_type);
}

// An embedded message is flagged by PidTagAttachMethod = 5 (ATTACH_EMBEDDED_MSG)
// or by an IID_IMessage prefix on its PidTagAttachDataObject value.
function tnef_file_is_embedded_message(file) {
  if (file.attach_method == 5)
    return (true);
  if (!file.data || file.data.length < IID_IMESSAGE.length)
    return (false);
  for (var i = 0; i < IID_IMESSAGE.length; i++) {
    if (file.data.charCodeAt(i) != IID_IMESSAGE[i])
      return (false);
  }
  return (true);
}

function tnef_file_unique_name(name, files) {
  if (!files || !tnef_file_name_used(name, files))
    return (name);

  var dot = name.lastIndexOf(".");
  var base = dot > 0 ? name.slice(0, dot) : name;
  var ext = dot > 0 ? name.slice(dot) : "";
  var count = 0;
  var candidate = name;
  while (tnef_file_name_used(candidate, files)) {
    candidate = base + count + ext;
    count++;
  }
  return (candidate);
}

// An embedded message (PidTagAttachMethod = 5, or an IID_IMessage-prefixed
// PidTagAttachDataObject) carries its message as a *nested TNEF stream*, not as
// RFC 5322. Handing those bytes to Thunderbird as message/rfc822 opens it but
// renders garbage. Instead, decode the nested stream and rebuild a real message
// so it opens readably (#96), like MimeKit's ConvertEmbeddedMessages.
var TNEF_EMBEDDED_MAX_DEPTH = 5;
var tnef_embedded_depth = 0;

// A minimal nsIInputStream look-alike over an in-memory binary string, so a
// nested TNEF stream can be parsed by tnef_parse() without a File.
function tnef_binary_stream(binary) {
  var offset = 0;
  return {
    available: function () {
      return binary.length - offset;
    },
    read8: function () {
      var byte = binary.charCodeAt(offset);
      offset += 1;
      return byte;
    },
    readByteArray: function (bytes) {
      var byteArray = [];
      for (var i = 0; i < bytes; i++)
        byteArray[i] = binary.charCodeAt(offset + i);
      offset += bytes;
      return byteArray;
    },
    readBytes: function (bytes) {
      var out = binary.substr(offset, bytes);
      offset += bytes;
      return out;
    },
  };
}

// UTF-8 encode a JS string into a binary string (one char per byte), used for
// RFC 2047 header encoding.
function tnef_utf8_string(str) {
  var out = "";
  for (var i = 0; i < str.length; i++) {
    var c = str.charCodeAt(i);
    if (c < 0x80) {
      out += String.fromCharCode(c);
    } else if (c < 0x800) {
      out += String.fromCharCode(0xc0 | (c >> 6), 0x80 | (c & 0x3f));
    } else {
      out += String.fromCharCode(0xe0 | (c >> 12), 0x80 | ((c >> 6) & 0x3f),
        0x80 | (c & 0x3f));
    }
  }
  return out;
}

// A message header value: no newlines, and RFC 2047 encoded when non-ASCII.
function tnef_mime_header_value(value) {
  var str = (value == null ? "" : "" + value)
    .replace(/[\r\n]+/g, " ")
    .replace(/\0/g, "")
    .trim();
  for (var i = 0; i < str.length; i++) {
    var c = str.charCodeAt(i);
    if (c < 32 || c > 126)
      return "=?utf-8?B?" + tnef_base64_encode(tnef_utf8_string(str)) + "?=";
  }
  return str;
}

// Base64 encode a binary string, wrapped to 76-character lines.
function tnef_base64_lines(str) {
  var encoded = tnef_base64_encode(str);
  var out = "";
  for (var i = 0; i < encoded.length; i += 76)
    out += encoded.substr(i, 76) + "\r\n";
  return out;
}

function tnef_charset_from_cpid(cpid) {
  if (!cpid || cpid == 65001)
    return "utf-8";
  return tnef_codepage_to_charset(cpid) || "utf-8";
}

function tnef_eml_sanitize_name(name) {
  return ("" + (name || "attachment")).replace(/[\r\n"]/g, "_");
}

// Rebuild a real RFC 5322 / MIME message from a decoded embedded message.
function tnef_assemble_embedded_eml(pkg, files) {
  var prefix = (prefs && prefs["body_part_prefix"]) || "body_part_";
  var html = null;
  var text = null;
  var rtf = null;

  for (var i = 0; i < files.length; i++) {
    var file = files[i];
    if (!file.name || file.name.indexOf(prefix) !== 0)
      continue;
    if (!html && /\.html$/i.test(file.name))
      html = file;
    else if (!text && /\.txt$/i.test(file.name))
      text = file;
    else if (!rtf && /\.rtf$/i.test(file.name))
      rtf = file;
  }

  var chosen = html || text || rtf || null;
  var bodyType;
  var bodyCharset = null;
  var bodyData;

  if (chosen) {
    bodyData = chosen.data;
    bodyType = /\.html$/i.test(chosen.name) ? "text/html" : "text/plain";
    if (bodyType == "text/plain")
      bodyCharset = tnef_charset_from_cpid(pkg.internet_cpid);
  } else if (pkg.body_text) {
    bodyData = pkg.body_text;
    bodyType = "text/plain";
    bodyCharset = tnef_charset_from_cpid(pkg.internet_cpid);
  } else {
    // No decodable body; still emit a valid (empty) message.
    bodyData = "The forwarded message had no decodable body.\r\n";
    bodyType = "text/plain";
    bodyCharset = "utf-8";
  }

  var attachments = [];
  for (var j = 0; j < files.length; j++) {
    if (files[j] !== chosen)
      attachments.push(files[j]);
  }

  var headers = [];
  var from = "";
  if (pkg.sender_name && pkg.sender_email)
    from = pkg.sender_name + " <" + pkg.sender_email + ">";
  else
    from = pkg.sender_email || pkg.sender_name || pkg.from || "";
  if (from)
    headers.push("From: " + tnef_mime_header_value(from));
  if (pkg.display_to)
    headers.push("To: " + tnef_mime_header_value(pkg.display_to));
  if (pkg.display_cc)
    headers.push("Cc: " + tnef_mime_header_value(pkg.display_cc));
  headers.push("Subject: " + tnef_mime_header_value(pkg.subject || ""));
  var date = pkg.submit_time || pkg.delivery_time;
  if (!(date instanceof Date))
    date = new Date();
  headers.push("Date: " + date.toUTCString());
  headers.push("MIME-Version: 1.0");

  var contentType = bodyType
    + (bodyCharset ? "; charset=\"" + bodyCharset + "\"" : "");
  var out = headers.join("\r\n") + "\r\n";

  if (attachments.length === 0) {
    out += "Content-Type: " + contentType + "\r\n";
    out += "Content-Transfer-Encoding: 8bit\r\n\r\n";
    out += bodyData + "\r\n";
    return out;
  }

  var boundary = "----=_LookOut_Embedded_Message";
  out += "Content-Type: multipart/mixed; boundary=\"" + boundary + "\"\r\n\r\n";
  out += "--" + boundary + "\r\n";
  out += "Content-Type: " + contentType + "\r\n";
  out += "Content-Transfer-Encoding: 8bit\r\n\r\n";
  out += bodyData + "\r\n";

  for (var a = 0; a < attachments.length; a++) {
    var att = attachments[a];
    var attName = tnef_eml_sanitize_name(att.name);
    out += "--" + boundary + "\r\n";
    out += "Content-Type: " + (att.type || "application/octet-stream")
      + "; name=\"" + attName + "\"\r\n";
    out += "Content-Disposition: attachment; filename=\"" + attName + "\"\r\n";
    out += "Content-Transfer-Encoding: base64\r\n\r\n";
    out += tnef_base64_lines(att.data);
  }
  out += "--" + boundary + "--\r\n";
  return out;
}

// Decode PidTagAttachDataObject of an embedded message into a real .eml.
// Returns null when the payload is not a nested TNEF stream (then the caller
// does not claim message/rfc822).
function tnef_decode_embedded_message(data) {
  if (!data || data.length <= 16)
    return null;

  // Strip the IID_IMessage prefix; the nested TNEF stream follows it.
  var nested = data.slice(16);
  if (nested.length < 6 || GETINT32(nested, 0) != TNEF_SIGNATURE)
    return null;
  if (tnef_embedded_depth >= TNEF_EMBEDDED_MAX_DEPTH)
    return null;

  tnef_embedded_depth++;
  try {
    var files = [];
    var nestedPkg = tnef_parse(
      tnef_binary_stream(nested),
      null,
      {
        onTnefFile: function (file_data, name, content_type, length, date) {
          files.push({
            data: file_data,
            name: name,
            type: content_type,
            len: length,
            date: date,
          });
        },
      },
      prefs,
    );
    if (!nestedPkg)
      return null;
    return tnef_assemble_embedded_eml(nestedPkg, files);
  } finally {
    tnef_embedded_depth--;
  }
}

// Give a completed attachment its final name and MIME type:
//   - a decodable embedded message becomes a real message/rfc822 "*.eml" (#96);
//   - otherwise a missing/generic type is derived from the extension (#111).
function tnef_file_finalize(file) {
  var files = file.pkg ? file.pkg.files : null;

  if (tnef_file_is_embedded_message(file)) {
    var eml = tnef_decode_embedded_message(file.data);
    if (eml) {
      file.data = eml;
      file.len = eml.length;
      file.mime_type = "message/rfc822";
      var base = file.name ? ("" + file.name) : tnef_file_munge_fname("", files, 0);
      if (!/\.eml$/i.test(base))
        base += ".eml";
      file.name = tnef_file_unique_name(base, files);
      return;
    }
    // Not a decodable embedded message: leave the type to the extension rule.
  }

  file.mime_type = tnef_resolve_content_type(file.mime_type, file.name);
}

function tnef_file_notify(file, listener, is_final) {
  tnef_file_finalize(file);

  tnef_log_msg("TNEF: Entering tnef_file_notify()", 6); //MKA
  tnef_log_msg("TNEF: Notifying onTnefFile listener of"
    + "\n            is_final: " + is_final
    + "\n            has_data: " + !!file.data
    + "\n            Displayname: " + file.name
    + "\n            Content-Type: " + file.mime_type
    + "\n            Length: " + file.len
    + "\n            Date: " + file.date, 7);

  if (!listener)
    return;
  
  if (!is_final) {
    throw new Error("tnef_file_notify() should now only be called once done, but is_final indicated otherwise. Something is wrong.")
  }

  if (file.data && listener.onTnefFile) {
    listener.onTnefFile(file.data, file.name, file.mime_type, file.len, file.date);
  }
}


function tnef_file_add_mapi_attrs(file, files, pkg, attrs) {
  var i = 0;

  for (i = 0; attrs[i]; i++) {
    if (attrs[i].num_values) {
      switch (attrs[i].name) {
        case MAPI_ATTACH_LONG_FILENAME:
          file.name = tnef_file_munge_fname(attrs[i].values[0], files, null);
          break;

        case MAPI_ATTACH_DATA_OBJ:
          file.len = attrs[i].values[0].length;
          file.data = attrs[i].values[0];
          break;

        case MAPI_ATTACH_METHOD:
          file.attach_method = attrs[i].values[0];
          break;

        case MAPI_ATTACH_MIME_TAG:
          file.mime_type = attrs[i].values[0];
          break;

        default:
          break;
      }
    }
  }
}

function tnef_file_add_attr(file, files, attr, pkg, listener) {
  assert(file && attr);
  if (!(file && attr))
    return;

  // we only care about some things... we will skip most attributes
  switch (attr.name) {
    case TNEF_ATTR_ATTACH_MODIFY_DATE:
      file.date = tnef_attr_parse_date(attr);
      break;

    case TNEF_ATTR_ATTACHMENT:
      var mapi_attrs = mapi_attr_read(attr.buf, attr.len);
      if (mapi_attrs) {
        if (prefs["attach_raw_mapi"]) {
          tnef_pack_handle_mapi_attrs(pkg, mapi_attrs, listener);
        }
        tnef_file_add_mapi_attrs(file, files, pkg, mapi_attrs);
        mapi_attrs = null;
      }
      break;

    case TNEF_ATTR_ATTACH_TITLE:
      file.name = tnef_file_munge_fname(attr.buf, files, pkg.code_page);
      break;

    case TNEF_ATTR_ATTACH_DATA:
      file.len = attr.len;
      file.data = attr.buf;
      break;

    default:
      break;
  }
}

// ---------- Tnef Date ----------

function tnef_date_parse(buf) {
  // yr, mo, da, hr, mi, se
  return (new Date(GETINT16(buf, 0), GETINT16(buf, 2) - 1, GETINT16(buf, 4),
    GETINT16(buf, 6), GETINT16(buf, 8), GETINT16(buf, 10)));
}


// ---------- Tnef Attr ----------

var MINIMUM_ATTR_LENGTH = 14; // 72
var tnef_byte_pos = 0;

// Object types
function TRP() {
}
TRP.prototype = {
  id: 0,
  chbgtrp: 0,
  cch: 0,
  cb: 0
}

function TRIPLE() {
}
TRIPLE.prototype = {
  trp: TRP(),
  sender_display_name: null,
  sender_address: null
}


// Attr -- storing a structure, formated according to file specification
function TnefAttr() {
}
TnefAttr.prototype = {
  lvl_type: 0,
  type: 0,
  name: 0,
  len: 0,
  buf: null
}


// Copy the date data from the attribute into a struct date
function tnef_attr_parse_date(attr) {
  assert(attr);
  assert(attr.type == TNEF_DATE);
  assert(attr.len >= 14);

  return (tnef_date_parse(attr.buf));
}

// Validate the checksum against attr.  The checksum is the sum of all the
//   bytes in the attribute data modulo 65536
function tnef_attr_check_checksum(attr, checksum) {
  var i, sum = 0;

  for (i = 0; i < attr.len; i++)
    sum += attr.buf.charCodeAt(i);

  sum &= 0xFFFF;

  tnef_log_msg("checksum = " + checksum + "  sum = " + sum, sum != checksum ? 3 : 8);

  return (sum == checksum);
}


function tnef_attr_incomplete(attr) {
  assert(attr);

  return (attr.len >= 0 && (attr.buf == null || attr.buf.length != attr.len));
}


function tnef_attr_read(instrm, prev_attr) {
  var attr = null;

  if (prev_attr) {
    attr = prev_attr;
  } else {
    attr = new TnefAttr();

    attr.lvl_type = instrm.read8();
    assert(attr.lvl_type == LVL_MESSAGE || attr.lvl_type == LVL_ATTACHMENT);

    attr.name = GETINT16(instrm.readByteArray(2));
    attr.type = GETINT16(instrm.readByteArray(2));
    attr.len = GETINT32(instrm.readByteArray(4));
    tnef_byte_pos += 9;
  }

  tnef_log_msg("TNEF: reading attr\n"
    + "  lvl_type: 0x" + to_hex(attr.lvl_type, 1)
    + ",  name: " + tnef_attr_name_to_string(attr.name)
    + ",  type: " + tnef_attr_type_to_string(attr.type)
    + ",  length: " + attr.len
    + ",  togo: " + (attr.len - (attr.buf ? attr.buf.length : 0))  // attr.buf might be NULL!
    + ",  pos in TNEF: " + (tnef_byte_pos - 9)
    , 15);  //MKA 6

  var available = instrm.available();
  if (available > 0) {
    var togo = 0;
    if (attr.buf) {
      togo = attr.len - attr.buf.length;
    } else {
      togo = attr.len;
      attr.buf = "";
    }
    if (togo > available)
      togo = available;

    attr.buf += instrm.readBytes(togo);
    tnef_byte_pos += togo;

    if (attr.buf.length == attr.len) {
      var checksum = GETINT16(instrm.readByteArray(2));
      tnef_byte_pos += 2;
      if (!tnef_attr_check_checksum(attr, checksum)) {
        tnef_log_msg("LookOut: TNEF attribute has invalid checksum, message may be corrupt\n", 5);
        //exit( 1 );
      } else {
        //tnef_attr_dbg_dump( attr );
      }
    } else {
      tnef_log_msg("TNEF: waiting for " + (attr.len - attr.buf.length) + " more bytes", 20); //MKA 8
    }
  }

  return (attr);
}


// ---------- MAPI -----------

var MULTI_VALUE_FLAG = 0x1000;
var GUID_EXISTS_FLAG = 0x8000;

function GUID() {
}
GUID.prototype = {
  data1: 0,
  data2: 0,
  data3: 0,
  data4: null
}

function MAPIAttr() {
}
MAPIAttr.prototype = {
  type: 0,
  name: 0,
  num_values: 0,
  values: null,
  guid: null,
  num_names: 0,
  names: null
}


function pad_to_4byte(x) {
  return ((x + 3) & ~3);
  //return( Math.ceil( x/4.0 )*4 );
}

function guid_parse_buf(buf, idx) {
  var guid = new GUID();
  guid.data4 = Array(8);

  assert(buf);

  guid.data1 = GETINT32(buf, idx);
  guid.data2 = GETINT16(buf, idx + 4);
  guid.data3 = GETINT16(buf, idx + 6);
  for (var i = 0; i < 8; i++)
    guid.data4[i] = typeof (buf) == "string" ? buf.charCodeAt(idx + 8 + i) : buf[idx + 8 + i];

  return (guid);
}

// parses out the MAPI attibutes hidden in the character buffer
export function mapi_attr_read(buf, len) {
  var idx = 0;
  var i = 0;
  var buflen = buf ? buf.length : 0;

  if (buflen < 4) {
    tnef_log_msg("TNEF: MAPI data is too short", 5);
    return (null);
  }

  var num_properties = GETINT32(buf, idx);

  // Reject counts that cannot possibly fit in the available buffer before
  // allocating arrays or looping from the untrusted value. Each property
  // needs at least a 2 byte type and a 2 byte name.
  if (!(num_properties <= Math.floor(buflen / 4))) {
    tnef_log_msg("TNEF: MAPI property count " + num_properties + " exceeds available data", 5);
    return (null);
  }

  var mattrs = Array(num_properties + 1);

  idx += 4;

  for (i = 0; i < num_properties; i++) {
    mattrs[i] = new MAPIAttr();

    mattrs[i].type = GETINT16(buf, idx);
    idx += 2;
    mattrs[i].name = GETINT16(buf, idx);
    idx += 2;

    // Multi-valued attributes have their type modified by the MULTI_VALUE_FLAG value
    if (mattrs[i].type & MULTI_VALUE_FLAG)
      mattrs[i].type -= MULTI_VALUE_FLAG;

    // handle special case of GUID prefixed properties
    if (mattrs[i].name & GUID_EXISTS_FLAG) {
      // copy GUID
      mattrs[i].guid = guid_parse_buf(buf, idx);
      idx += 16;

      mattrs[i].num_names = GETINT32(buf, idx);
      idx += 4;
      // Each named property needs at least a 4 byte length prefix.
      if (!(mattrs[i].num_names <= Math.floor((buflen - idx) / 4))) {
        tnef_log_msg("TNEF: MAPI name count " + mattrs[i].num_names + " exceeds available data", 5);
        return (null);
      }
      if (mattrs[i].num_names > 0) {
        // FIXME: do something useful here!
        var i2 = 0;

        mattrs[i].names = Array(mattrs[i].num_names);

        for (i2 = 0; i2 < mattrs[i].num_names; i2++) {
          var name_len = GETINT32(buf, idx);
          idx += 4;

          // read the data into a buffer
          mattrs[i].names[i2] = buf.substr(idx, name_len);

          // But what are we going to do with it?

          idx += pad_to_4byte(name_len);
        }
      } else {
        // get the 'real' name
        mattrs[i].name = GETINT32(buf, idx);
        idx += 4;
      }
    }

    switch (mattrs[i].type) {
      case MAPI_NULL:
        mattrs[i].num_values = 0;
        mattrs[i].values = null;
        break;

      case MAPI_SHORT:    // 2 bytes with a 2 byte pad
      case MAPI_BOOLEAN:
        mattrs[i].num_values = 1;
        mattrs[i].values = [GETINT16(buf, idx)];
        idx += 4; // advance by 4 because 2 byte pad
        break;

      case MAPI_INT:
      case MAPI_ERROR:
        mattrs[i].num_values = 1;
        mattrs[i].values = [GETINT32(buf, idx)];
        idx += 4;
        break;

      case MAPI_FLOAT:      // 4 bytes
        mattrs[i].num_values = 1;
        mattrs[i].values = [GETFLT32(buf, idx)];
        idx += 4;
        break;

      case MAPI_DOUBLE:
      case MAPI_CURRENCY:
        mattrs[i].num_values = 1;
        mattrs[i].values = [GETDBL64(buf, idx)];
        idx += 8;
        break;

      case MAPI_INT64:
        mattrs[i].num_values = 1;
        mattrs[i].values = [GETINT64(buf, idx)];
        idx += 8;
        break;

      case MAPI_APPTIME:
      case MAPI_SYSTIME:         // 8 bytes
        mattrs[i].num_values = 1;
        mattrs[i].values = [new Date((GETINT64(buf, idx) - 0x019db1ded53e8000) * 0.0001)];
        idx += 8;
        break;

      case MAPI_CLSID:
        mattrs[i].num_values = 1;
        mattrs[i].values = [guid_parse_buf(buf, idx)];
        idx += 16; //sizeof (GUID);
        break;

      case MAPI_STRING:
      case MAPI_UNICODE_STRING:
      case MAPI_OBJECT:
      case MAPI_BINARY:       // variable length
      case MAPI_UNSPECIFIED:
        mattrs[i].num_values = GETINT32(buf, idx);
        idx += 4;
        // Each value needs at least a 4 byte length prefix.
        if (!(mattrs[i].num_values <= Math.floor((buflen - idx) / 4))) {
          tnef_log_msg("TNEF: MAPI value count " + mattrs[i].num_values + " exceeds available data", 5);
          return (null);
        }
        mattrs[i].values = new Array(mattrs[i].num_values);
        for (var val_idx = 0; val_idx < mattrs[i].num_values; val_idx++) {
          var val_len = GETINT32(buf, idx);
          idx += 4;

          //if( mattrs[i].name == MAPI_STRING ) // name ?
          //  val_len--; // kill c style string terminator

          if (mattrs[i].type == MAPI_UNICODE_STRING) {
            mattrs[i].values[val_idx] = GETUTF16(buf, idx, (val_len - 1) >> 1);
          } else if (mattrs[i].type == MAPI_STRING) {// name ?
            mattrs[i].values[val_idx] = buf.substr(idx, val_len - 1); // - 1 to kill c style string terminator
          } else {
            mattrs[i].values[val_idx] = buf.substr(idx, val_len); // this may not be right, substr may react to '\0'.
          }
          idx += pad_to_4byte(val_len);
        }
        break;
      default:
        break;
    }
    //if (DEBUG_ON) mapi_attr_dump (a);
  }
  mattrs[i] = null;

  return (mattrs);
}

function mapi_attr_find(mattrs, name_id) {
  var i;

  if (!mattrs)
    return (null);

  for (i = 0; mattrs[i] && mattrs[i].name != name_id; i++);
  if (mattrs[i]) {

    return (mattrs[i]);
  } else
    return (null);
}

// ---------- RTF -----------

var rtf_uncompressed_magic = 0x414c454d;
var rtf_compressed_magic = 0x75465a4c;
var MAX_RTF_OUTPUT = 16 * 1024 * 1024;
var rtf_prebuf = String("{\\rtf1\\ansi\\mac\\deff0\\deftab720{\\fonttbl;}{\\f0\\fnil \\froman \\fswiss \\fmodern \\fscript \\fdecor MS Sans SerifSymbolArialTimes New RomanCourier{\\colortbl\\red0\\green0\\blue0\r\n\\par \\pard\\plain\\f0\\fs20\\b\\i\\u\\tab\\tx");


function is_rtf_data(data) {
  var compr_size = 0;
  var uncompr_size = 0;
  var magic;
  var idx = 0;

  compr_size = GETINT32(data, idx);
  idx += 4;
  uncompr_size = GETINT32(data, idx);
  idx += 4;
  magic = GETINT32(data, idx);
  idx += 4;

  if (magic == rtf_uncompressed_magic || magic == rtf_compressed_magic)
    return 1;
  return 0;
}

function rtf_output_to_string(output) {
  var result = "";
  for (var start = 0; start < output.length; start += 8192)
    result += String.fromCharCode.apply(null, output.slice(start, start + 8192));
  return result;
}

function decompress_rtf_data(src, len) {
  const dictionary = new Uint8Array(4096);
  const output = [];
  var srcPos = 0;
  var writePos = 0;

  // Never expand beyond the caller's limit, regardless of declared sizes.
  if (!(len <= MAX_RTF_OUTPUT))
    return null;

  for (var i = 0; i < rtf_prebuf.length; i++)
    dictionary[writePos++] = rtf_prebuf.charCodeAt(i);

  while (output.length < len) {
    if (srcPos >= src.length) {
      tnef_log_msg("RTF buffer overrun, input file may be corrupted", 5);
      break;
    }

    var flags = src.charCodeAt(srcPos++);
    for (var bit = 0; bit < 8 && output.length < len; bit++) {
      if ((flags & (1 << bit)) != 0) { // reference
        if (srcPos + 1 >= src.length) {
          tnef_log_msg("RTF buffer overrun, input file may be corrupted", 5);
          return null;
        }

        var offset = (src.charCodeAt(srcPos++) << 4) | (src.charCodeAt(srcPos) >> 4);
        var length = (src.charCodeAt(srcPos++) & 0x0f) + 2;

        if (offset == writePos)
          return rtf_output_to_string(output);

        for (var j = 0; j < length && output.length < len; j++) {
          var c = dictionary[offset];
          output.push(c);
          dictionary[writePos] = c;
          offset = (offset + 1) & 0xfff;
          writePos = (writePos + 1) & 0xfff;
        }
      } else { // literal
        if (srcPos >= src.length) {
          tnef_log_msg("RTF buffer overrun, input file may be corrupted", 5);
          return null;
        }

        var c = src.charCodeAt(srcPos++);
        output.push(c);
        dictionary[writePos] = c;
        writePos = (writePos + 1) & 0xfff;
      }
    }
  }

  return rtf_output_to_string(output);
}


export function rtf_data_parse(data, len) {
  var out_data = null;
  var compr_size = 0;
  var uncompr_size = 0;
  var magic;
  var idx = 0;

  if (len < 16 || data.length < len) {
    tnef_log_msg("RTF data is too short", 5);
    return null;
  }

  compr_size = GETINT32(data, idx);
  idx += 4;
  uncompr_size = GETINT32(data, idx);
  idx += 4;
  magic = GETINT32(data, idx);
  idx += 4;
  GETINT32(data, idx); // checksum
  idx += 4;

  if (compr_size + 4 != len) {
    tnef_log_msg("size does not match: got " + (compr_size + 4) + ", expected: " + len, 5);
    return null;
  }

  if (!(uncompr_size <= MAX_RTF_OUTPUT)) {
    tnef_log_msg("RTF: declared output size " + uncompr_size + " exceeds limit", 5);
    return null;
  }

  if (magic == rtf_uncompressed_magic) { // uncompressed rtf stream
    if (uncompr_size != len - idx)
      return null;
    out_data = data.slice(idx, idx + uncompr_size);
  } else if (magic == rtf_compressed_magic) { // compressed rtf stream
    out_data = decompress_rtf_data(data.slice(idx, len), uncompr_size);
    if (out_data != null && out_data.length != uncompr_size)
      return null;
  }

  return (out_data);
}


function rtf_to_escaped_text(rtf_data) {
  var is_str = typeof (rtf_data) == "string";
  var index, cur_char, in_escape = false, in_par = false, target;
  var block_depth = 0;
  var text = "";

  target = rtf_data.indexOf("When");
  index = rtf_data.indexOf("\\pard\\plain");
  if (index < 0)
    index = 0;
  for (; index < rtf_data.length; index++) {
    if (is_str)
      cur_char = rtf_data.charAt(index);
    else
      cur_char = rtf_data[index];

    if (cur_char == '}') {
      block_depth--;
      in_escape = false;
    } else if (cur_char == '{') {
      block_depth++;
    } else {
      if (cur_char == '\\')
        in_escape = true;
      else if (in_escape && " \t\n\r".indexOf(cur_char) >= 0)
        in_escape = false;

      if (index == target)
        tnef_log_msg("found target block_depth = " + block_depth + ", in_escape = " + in_escape, 7);
      if (block_depth == 1 && !in_escape) {
        if (cur_char != '\r') {
          text += mescape(cur_char);
        }
      }
    }
  }

  text += "\n";

  return (text);
}



// ---------- Tnef -----------

//static size_t filesize;

/* TNEF signature.  Equivalent to the magic cookie for a TNEF file. */
var TNEF_SIGNATURE = 0x223e9f78;


function TnefListenerInterface() {
}
TnefListenerInterface.prototype = {
  onTnefStart: function (filename, content_type, length, date) { },
  onTnefData: function (position, data) { },
  onTnefEnd: function () { }
}

function TnefPackage() {
  this.files = [];
}
TnefPackage.prototype = {
  msg_class: null,
  cur_file: null,
  cur_attr: null,
  num_body_parts: 0,
  msg_header: null,
  code_page: 0,
  subject: null,
  sender_name: null,
  sender_email: null,
  display_to: null,
  display_cc: null,
  submit_time: null,
  delivery_time: null,
  body_text: null,
  internet_cpid: 0,
  from: null
}

//MessageBodyTypes {
var MSG_TEXT = 't';
var MSG_HTML = 'h';
var MSG_RTF = 'r';
var MSG_ICAL = 'i';
var MSG_VCARD = 'v';
//}

function strtrim(str) {
  var match = (str ? '' + str : '').match(/\S+(\s+\S+)*/);
  return (match && match.length > 0 ? match[0] : '');
}

//MKA  gHeaderParser was removed in Thunderbird 13, but nsIMsgHeaderParser is still
//     available!
//     https://developer.mozilla.org/en-US/docs/XPCOM_Interface_Reference/nsIMsgHeaderParser

// This is needed because nsIMsgHeaderParser cannot handle the commas MS allows
// in the phrase and hangs if the email is invalid
function decompose_rfc822_address(address) {
  var re = new RegExp("@");
  if (!re.test(address)) { // no email address so this is just a phrase
    tnef_log_msg("TNEF: Not an address: " + address, 6);
    parts = [address, ""];
  } else {
    // allowing comma in phrase for MS
    var parts = address.match(/^\s*((?:[^\x28\x29\x3c\x3e\x40\x3a\x3b\x5b\x5c\x5d]+|\x22[^\x22]*\x22)*)[\x3c\x28]([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,6})[\x29\x3e]\s*$/i);
    if (!parts) // just an address
      parts = address.match(/^\s*()([A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,6})$/i);
    if (parts) // if either of the regex matches grab off the full match element
      parts.shift();
  }
  if (parts) // if we have something work it over
    parts[0] = strtrim(parts[0]); // trim up the phrase

  return (parts);
}

function tnef_pack_get_name_addr(pkg, orig_name_addr) {
  tnef_log_msg("TNEF: Parsing original address line: " + orig_name_addr, 6);
  var orig_addr_parts = decompose_rfc822_address(orig_name_addr);

  // if email address not in the name_addr then hunt through the message header
  if (pkg.msg_header && (!orig_addr_parts[1] || orig_addr_parts[1] == "")) {
    var all_addrs = [], all_names = [];
    var addrs = {}, names = {}, full_names = {};
    var i, num_addrs;

    function rm_quotes(element, idx, array) {
      if (array[idx]) {
        var matches = array[idx].match(/\042([^\042]*)\042|\047([^\047]*)\047/);
        if (matches && matches.length > 0)
          array[idx] = matches.length < 2 || (matches[1] && matches[1] != "") ? matches[1] : matches[2];
      }
    }

    orig_addr_parts[1] = "";

    var all_addrs;

    let addresses = MailServices.headerParser.parseEncodedHeader(pkg.msg_header.author);
    for (let addr of addresses) {
      all_addrs = all_addrs.concat(addr.email);
      all_names = all_names.concat(addr.name);
    }

    addresses = MailServices.headerParser.parseEncodedHeader(pkg.msg_header.recipients);
    for (let addr of addresses) {
      all_addrs = all_addrs.concat(addr.email);
      all_names = all_names.concat(addr.name);
    }

    addresses = MailServices.headerParser.parseEncodedHeader(pkg.msg_header.ccList);
    for (let addr of addresses) {
      all_addrs = all_addrs.concat(addr.email);
      all_names = all_names.concat(addr.name);
    }

    all_names.forEach(rm_quotes);

    for (i = 0; i < all_names.length && orig_addr_parts[1] == ""; i++)
      if (all_names[i] == orig_addr_parts[0])
        orig_addr_parts[1] = all_addrs[i];
  }

  return (orig_addr_parts);
}

function tnef_pack_data_left(instrm) {
  var dl = instrm.available();

  if (dl > 0 && dl < MINIMUM_ATTR_LENGTH) {
    tnef_log_msg("ERROR: garbage at end of file.\n", 5);
    return (false);
  }

  return (true);
}


// Reads and decodes a object from the stream
function tnef_pack_read_object(pkg, instrm) {
  var togo = 0;

  if (pkg.cur_attr)
    togo = pkg.cur_attr.len - pkg.cur_attr.buf.length;
  else
    togo = MINIMUM_ATTR_LENGTH;

  // peek to see if there is more to read from this stream
  if (!pkg.cur_attr && instrm.available() < togo)
    return (null);

  return (tnef_attr_read(instrm, pkg.cur_attr));
}


function tnef_pack_handle_body_part(pkg, data, len, content_type, listener) {
  if (!data)
    return;

  var body_part_prefix = prefs["body_part_prefix"];

  var file = new TnefFile(pkg);

  if (typeof (data) == "Array")
    file.data = String.fromCharCode.apply(null, data);
  else
    file.data = data;

  file.name = body_part_prefix + pkg.num_body_parts;
  switch (content_type) {
    case "text/plain": file.name += ".txt"; break;
    case "text/html": file.name += ".html"; break;
    case "application/rtf": file.name += ".rtf"; break;
    case "text/calendar": file.name += ".ics"; break;
    case "text/x-vcard": file.name += ".vcf"; break;
  }
  file.len = len;
  file.mime_type = content_type;
  tnef_file_notify(file, listener, true);

  pkg.num_body_parts++;
}

function tnef_pack_handle_text_attr(pkg, attr, listener) {
  tnef_pack_handle_body_part(pkg, attr.buf, attr.len, "text/plain", listener);
}

function tnef_pack_handle_html_data(pkg, mattr, listener) {
  for (var j = 0; j < mattr.num_values; j++)
    tnef_pack_handle_body_part(pkg, mattr.values[j], mattr.values[j].length, "text/html", listener);
}


function tnef_pack_handle_rtf_data(pkg, mattr, listener) {
  for (var j = 0; j < mattr.num_values; j++) {
    if (is_rtf_data(mattr.values[j])) {
      var rtf_data = rtf_data_parse(mattr.values[j], mattr.values[j].length);
      if (rtf_data)
        tnef_pack_handle_body_part(pkg, rtf_data, rtf_data.length, "application/rtf", listener);
    }
  }
}


function format_guid(guid) {
  var data4 = "";
  for (var i = 0; i < guid.data4.length; i++)
    data4 += to_hex(guid.data4[i], 1);

  return to_hex(guid.data1, 4) + "-" +
    to_hex(guid.data2, 2) + "-" +
    to_hex(guid.data3, 2) + "-" +
    data4.slice(0, 4) + "-" + data4.slice(4);
}

function tnef_pack_handle_mapi_attrs(pkg, mattrs, listener) {
  var data = "";
  var i = 0;

  if (!mattrs)
    return (null);

  for (i = 0; i < mattrs.length && mattrs[i]; i++) {
    data += mattr_name_to_string(mattrs[i].name, pkg.msg_class) +
      ": type=" + mattr_type_to_string(mattrs[i].type) + ";";
    if (mattrs[i].type == MAPI_NULL) {
      data += " value=null";
    } else if (mattrs[i].values) {
      switch (mattrs[i].type) {
        case MAPI_CLSID:
          data += " value=" + format_guid(mattrs[i].values[0]);
          break;
        case MAPI_INT64:
          data += " value=" + to_hex(mattrs[i].values[0], 8);
          break;
        case MAPI_BINARY:
          if (mattrs[i].num_values > 1)
            data += " num-values=" + mattrs[i].num_values + ";";
          data += " data=base64," + tnef_base64_encode(mattrs[i].values[0]);
          break;
        default:
          if (mattrs[i].num_values > 1)
            data += " num-values=" + mattrs[i].num_values + ";";
          data += " value='" + mattrs[i].values[0] + "'";
          break;
      }
    } else {
      data += " void";
    }
    data += "\n";

    //if (DEBUG_ON) mapi_attr_dump (a);
  }

  tnef_pack_handle_body_part(pkg, data, data.length, "text/plain", listener);
}

function mescape(str) {
  return ("" + str)
    .replace(/\\/g, "\\\\")
    .replace(/\r\n|\r|\n/g, "\\n")
    .replace(/\t/g, "\\t")
    .replace(/,/g, "\\,")
    .replace(/;/g, "\\;")
    .replace(/"/g, "\\\"");
}

function tnef_pack_handle_contact_data(pkg, mattrs, listener) {
  var vcal_str = "";
  var mattr = null;
  var has_fn = false;

  mattr = mapi_attr_find(mattrs, MAPI_SENDER_SEARCH_KEY);
  if (!mattr || mattr.values[0] == 0)
    mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_ORGANIZER_ALIAS);
  if (mattr && mattr.num_values > 0) {
    if (("" + mattr.values[0]).trim() != "") {
      vcal_str += "FN:" + mescape(mattr.values[0]) + "\n";
      has_fn = true;
    }
  }
  mattr = mapi_attr_find(mattrs, MAPI_COMPANY_NAME);
  if (mattr && mattr.num_values > 0) {
    vcal_str += "ORG:" + mescape(mattr.values[0]) + "\n";
  }
  mattr = mapi_attr_find(mattrs, MAPI_TITLE);
  if (mattr && mattr.num_values > 0) {
    vcal_str += "TITLE:" + mescape(mattr.values[0]) + "\n";
  }

  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_BUSINESS_PHONE);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=work,voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_HOME_PHONE);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=home,voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_PRIMARY_PHONE);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=pref,voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_BUSINESS_PHONE_2);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=work,voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_OTHER_PHONE);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_MOBILE_PHONE);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=cell,voice:" + mescape(mattr.values[0]) + "\n";
  mattr = mapi_attr_find(mattrs, MAPI_CONTACT_BUSINESS_FAX);
  if (mattr && mattr.num_values > 0)
    vcal_str += "TEL;TYPE=work,fax:" + mescape(mattr.values[0]) + "\n";

  if (has_fn) {
    vcal_str = "VERSION:2.1\n" + vcal_str;
    vcal_str = "PRODID:-//Mozilla//Mozilla Mail//EN\n" + vcal_str;
    vcal_str = "BEGIN:VCARD\n" + vcal_str;
    // Wrap it up
    vcal_str += "END:VCARD\n";

    tnef_pack_handle_body_part(pkg, vcal_str, vcal_str.length, "text/x-vcard", listener);
  } else {
    tnef_log_msg("TNEF: VCF file is empty, Skipping", 6);
  }
}


function date_from_1601_mins(mins_1601) {
  const mins_1601_1970 = 11644473600 / 60;
  return (new Date((mins_1601 - mins_1601_1970) * 60e6));
}


function ical_date_string(dt) {
  return ("" + dt.getUTCFullYear() + ntoa_pad(dt.getUTCMonth() + 1, 2) +
    ntoa_pad(dt.getUTCDate(), 2) + "T" + ntoa_pad(dt.getUTCHours(), 2) +
    ntoa_pad(dt.getUTCMinutes(), 2) + ntoa_pad(dt.getUTCSeconds(), 2) + "Z");
}


function ical_date_only_string(dt) {
  return ("" + dt.getUTCFullYear() + ntoa_pad(dt.getUTCMonth() + 1, 2) +
    ntoa_pad(dt.getUTCDate(), 2));
}


function ical_day_list_from_bitset(bits) {
  var days = [];
  if (bits & 0x01) days.push("SU");
  if (bits & 0x02) days.push("MO");
  if (bits & 0x04) days.push("TU");
  if (bits & 0x08) days.push("WE");
  if (bits & 0x10) days.push("TH");
  if (bits & 0x20) days.push("FR");
  if (bits & 0x40) days.push("SA");
  return days.join(",");
}


function tnef_pack_appt_attendees_ics(pkg, liststr, role) {
  var vcal_str = "";
  var atnd = 0;
  var attendees;

  if (liststr == "")
    return ("");

  attendees = liststr.split(";");
  attendees = attendees.filter(function (e) { return e });

  for (atnd = 0; atnd < attendees.length; atnd++) {
    if (!attendees[atnd].replace(/[^\x20-\x7E]+/g, '')) {
      continue;
    }
    var parts = tnef_pack_get_name_addr(pkg, attendees[atnd]);
    let parts_test = parts[0].replace(/[^\x20-\x7E]+/g, '');
    if (parts_test) {
      vcal_str += "ATTENDEE;PARTSTAT=NEEDS-ACTION;ROLE=" + role + ";RSVP=TRUE";
      if (parts.length > 1 && parts[1] && parts[1] != "") {
        vcal_str += ";CN=\"" + mescape(parts[0]) + "\":mailto:\"" + mescape(parts[1]) + "\"\n";
      } else {
        vcal_str += ":" + mescape(parts[0]) + "\n";
      }
    }
  }

  return (vcal_str);
}


function tnef_pack_handle_appt_data(pkg, mattrs, listener) {
  var vcal_str = "BEGIN:VCALENDAR\n";
  var mattr = null;
  var has_content = false;
  var is_meeting = pkg.msg_class.indexOf(".Meeting.") >= 0;

  if (pkg.msg_class && (pkg.msg_class.indexOf(".MtgCncl") >= 0 ||
    pkg.msg_class.indexOf(".Meeting.Canceled") >= 0))
    vcal_str += "METHOD:CANCEL\n";
  else
    vcal_str += "METHOD:REQUEST\n";

  vcal_str += "PRODID:-//Mozilla//Mozilla Mail//EN\n";
  vcal_str += "VERSION:2.0\n";
  vcal_str += "BEGIN:VEVENT\n";

  mattr = mapi_attr_find(mattrs, MAPI_MEETING_CLEAN_GLOBAL_OBJECT_ID);
  if (!mattr || mattr.values[0] == 0)
    mattr = mapi_attr_find(mattrs, MAPI_MEETING_GLOBAL_OBJECT_ID);
  if (!mattr || mattr.values[0] == 0)
    mattr = mapi_attr_find(mattrs, MAPI_MAPPING_SIGNATURE);
  if (mattr && mattr.num_values > 0) {
    var i = 0;

    vcal_str += "UID:";
    for (i = 0; i < mattr.values[0].length; i++)
      vcal_str += to_hex(mattr.values[0].charCodeAt(i), 1);
    vcal_str += "\n";
    has_content = true;
  }

  // Sequence
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_SEQUENCE);
  if (mattr && mattr.num_values > 0) {
    vcal_str += "SEQUENCE:" + mattr.values[0] + "\n";
    has_content = true;
  }

  mattr = mapi_attr_find(mattrs, MAPI_PRIMARY_SEND_ACCOUNT);
  if (mattr && mattr.num_values > 0) {
    var parts = mattr.values[0].split("\x01");
    if (parts.length) {
      vcal_str += "ORGANIZER;CN=\"" + mescape(parts[2]) + "\":mailto:" + mescape(parts[1]) + "\n";
      has_content = true;
    }
  }
  if (!mattr || mattr.values[0] == 0) {
    var parts;
    mattr = mapi_attr_find(mattrs, MAPI_SENDER_NAME);
    var mattr2 = mapi_attr_find(mattrs, MAPI_SENDER_EMAIL_ADDRESS);
    if (mattr && mattr.num_values > 0 && mattr2 && mattr2.num_values > 0) {
      parts = [mattr.values[0], mattr2.values[0]];
    } else {
      if (!mattr || mattr.values[0] == 0)
        mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_ORGANIZER_ALIAS);
      if (!mattr || mattr.values[0] == 0)
        mattr = mapi_attr_find(mattrs, MAPI_CREATOR_NAME);
      if (!mattr || mattr.values[0] == 0)
        mattr = mapi_attr_find(mattrs, MAPI_TASK_F_CREATOR);
      if (mattr && mattr.num_values > 0)
        parts = tnef_pack_get_name_addr(pkg, mattr.values[0]);
    }
    if (parts) {
      vcal_str += "ORGANIZER;PARTSTAT=ACCEPTED;ROLE=CHAIR";
      if (parts[1] && parts[1] != "")
        vcal_str += ";CN=\"" + mescape(parts[0]) + "\":mailto:" + mescape(parts[1]) + "\n";
      else
        vcal_str += ":" + mescape(parts[0]) + "\n";
      has_content = true;
    }
  }

  // Required Attendees
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_REQUIRED_ATTENDEES);
  if (!mattr || mattr.values[0] == 0)
    mattr = mapi_attr_find(mattrs, MAPI_MEETING_REQUIRED_ATTENDEES);
  if (mattr && mattr.num_values > 0) {
    var required_attendees = tnef_pack_appt_attendees_ics(pkg, mattr.values[0], "REQ-PARTICIPANT");
    if (required_attendees) {
      vcal_str += required_attendees;
      has_content = true;
    }
  }

  // Optional attendees
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_OPTIONAL_ATTENDEES);
  if (!mattr || mattr.values[0] == 0)
    mattr = mapi_attr_find(mattrs, MAPI_MEETING_OPTIONAL_ATTENDEES);
  if (mattr && mattr.num_values > 0) {
    var optional_attendees = tnef_pack_appt_attendees_ics(pkg, mattr.values[0], "OPT-PARTICIPANT");
    if (optional_attendees) {
      vcal_str += optional_attendees;
      has_content = true;
    }
  }

  mattr = mapi_attr_find(mattrs, MAPI_CONVERSATION_TOPIC);
  if (mattr) {
    vcal_str += "SUMMARY:" + mescape(mattr.values[0]) + "\n";
    has_content = true;
  }

  mattr = mapi_attr_find(mattrs, MAPI_RTF_COMPRESSED);
  if (mattr) {
    var rtf_data = rtf_data_parse(mattr.values[0], mattr.values[0].length);
    vcal_str += "DESCRIPTION:" + rtf_to_escaped_text(rtf_data);
    has_content = true;
  }

  // Location
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_LOCATION);
  if (mattr) {
    vcal_str += "LOCATION:" + mescape(mattr.values[0]) + "\n";
    has_content = true;
  }

  var all_day = false;
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_ALL_DAY);
  if (mattr && mattr.num_values > 0)
    all_day = mattr.values[0] != 0;

  // Date Start
  mattr = mapi_attr_find(mattrs, MAPI_START_DATE);
  if (!mattr || !mattr.num_values)
    mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_START_WHOLE);
  if (!mattr || !mattr.num_values)
    mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_START_DATE);
  if (mattr && mattr.num_values) {
    var dt = mattr.values[0];
    if (all_day)
      vcal_str += "DTSTART;VALUE=DATE:" + ical_date_only_string(dt) + "\n";
    else
      vcal_str += "DTSTART:" + ical_date_string(dt) + "\n";
    has_content = true;
  }

  // Date End
  mattr = mapi_attr_find(mattrs, MAPI_END_DATE);
  if (!mattr || !mattr.num_values)
    mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_END_WHOLE);
  if (!mattr || !mattr.num_values)
    mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_END_DATE);
  if (mattr && mattr.num_values) {
    var dt = mattr.values[0];
    if (all_day)
      vcal_str += "DTEND;VALUE=DATE:" + ical_date_only_string(dt) + "\n";
    else
      vcal_str += "DTEND:" + ical_date_string(dt) + "\n";
    has_content = true;
  }

  // Date Stamp
  mattr = mapi_attr_find(mattrs, MAPI_CREATION_TIME);
  if (mattr && mattr.num_values) {
    var dt = mattr.values[0];
    vcal_str += "CREATED:" + ical_date_string(dt) + "\n";
    has_content = true;
  }

  // Class
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_SEQUENCE_TIME);
  if (mattr && mattr.num_values) {
    //vcal_str += "CLASS:" + (mattr.values[0] == 1 ? "PRIVATE" : "PUBLIC") + "\n";
  }

  const MAPI_APPT_RECUR_FREQ_DAILY = 0x200A;
  const MAPI_APPT_RECUR_FREQ_WEEKLY = 0x200B;
  const MAPI_APPT_RECUR_FREQ_MONTHLY = 0x200C;
  const MAPI_APPT_RECUR_FREQ_YEARLY = 0x200D;
  const MAPI_APPT_RECUR_PATT_DAY = 0x0000;
  const MAPI_APPT_RECUR_PATT_WEEK = 0x0001;
  const MAPI_APPT_RECUR_PATT_MONTH = 0x0002;
  const MAPI_APPT_RECUR_PATT_MONTH_NTH = 0x0003;
  const MAPI_APPT_RECUR_PATT_MONTH_END = 0x0004;
  const MAPI_APPT_RECUR_PATT_HJ_MONTH = 0x000A;
  const MAPI_APPT_RECUR_PATT_HJ_MONTH_NTH = 0x000B;
  const MAPI_APPT_RECUR_PATT_HJ_MONTH_END = 0x000C;
  const MAPI_APPT_RECUR_END_AFTER_DATE = 0x00002021;
  const MAPI_APPT_RECUR_END_AFTER_OCCURS = 0x00002022;
  const MAPI_APPT_RECUR_END_NEVER = 0x00002023;
  const MAPI_APPT_RECUR_END_NEVER_EVER = 0xFFFFFFFF;

  // Recurrence
  mattr = mapi_attr_find(mattrs, MAPI_APPOINTMENT_RECUR);
  if (mattr && mattr.num_values) {
    var recur_freq = GETINT16(mattr.values[0], 4), patt_type = GETINT16(mattr.values[0], 6);
    var cal_type = GETINT16(mattr.values[0], 8), first_date = GETINT32(mattr.values[0], 10);
    var period = GETINT32(mattr.values[0], 14), sliding_flag = GETINT32(mattr.values[0], 18);
    var patt_type_spec = GETINT32(mattr.values[0], 22);
    var patt_type_spec2 = GETINT32(mattr.values[0], 26);
    var pts_off = (patt_type == MAPI_APPT_RECUR_PATT_DAY ? 0 :
      (patt_type == MAPI_APPT_RECUR_PATT_MONTH_NTH ||
        patt_type == MAPI_APPT_RECUR_PATT_HJ_MONTH_NTH) ? 8 : 4);
    var end_type = GETINT32(mattr.values[0], 22 + pts_off);
    var occur_cnt = GETINT32(mattr.values[0], 26 + pts_off);
    var first_dow = GETINT32(mattr.values[0], 30 + pts_off);
    var del_inst_cnt = GETINT32(mattr.values[0], 34 + pts_off);
    var del_inst_start = 38 + pts_off, del_inst_end = del_inst_start + 4 * del_inst_cnt;
    var mod_inst_cnt = GETINT32(mattr.values[0], del_inst_end);
    var mod_inst_start = del_inst_end + 4, mod_inst_end = mod_inst_start + 4 * mod_inst_cnt;
    var start_date = date_from_1601_mins(GETINT32(mattr.values[0], mod_inst_end));
    var end_date = date_from_1601_mins(GETINT32(mattr.values[0], mod_inst_end + 4));

    vcal_str += "RRULE:";
    switch (recur_freq) {
      case MAPI_APPT_RECUR_FREQ_DAILY: vcal_str += "FREQ=DAILY"; break;
      case MAPI_APPT_RECUR_FREQ_WEEKLY: vcal_str += "FREQ=WEEKLY"; break;
      case MAPI_APPT_RECUR_FREQ_MONTHLY: vcal_str += "FREQ=MONTHLY"; break;
      case MAPI_APPT_RECUR_FREQ_YEARLY: vcal_str += "FREQ=YEARLY"; break;
    }

    vcal_str += ";INTERVAL=" + period * (recur_freq == MAPI_APPT_RECUR_FREQ_DAILY ? 1 / 1440 : 1);

    switch (end_type) {
      case MAPI_APPT_RECUR_END_AFTER_DATE: vcal_str += ";UNTIL=" + ical_date_string(end_date); break;
      case MAPI_APPT_RECUR_END_AFTER_OCCURS: vcal_str += ";COUNT=" + occur_cnt; break;
      case MAPI_APPT_RECUR_END_NEVER: case MAPI_APPT_RECUR_END_NEVER_EVER: break;
    }

    switch (patt_type) {
      case MAPI_APPT_RECUR_PATT_WEEK:
        vcal_str += ";BYDAY=" + ical_day_list_from_bitset(patt_type_spec);
        break;
      case MAPI_APPT_RECUR_PATT_MONTH: case MAPI_APPT_RECUR_PATT_MONTH_END:
      case MAPI_APPT_RECUR_PATT_HJ_MONTH: case MAPI_APPT_RECUR_PATT_HJ_MONTH_END:
        vcal_str += ";BYMONTHDAY=" + patt_type_spec;
        break;
      case MAPI_APPT_RECUR_PATT_MONTH_NTH: case MAPI_APPT_RECUR_PATT_HJ_MONTH_NTH:
        vcal_str += ";BYDAY=" + ical_day_list_from_bitset(patt_type_spec);
        vcal_str += ";BYSETPOS=" + (patt_type_spec2 == 0x05 ? -1 : patt_type_spec2);
    }

    vcal_str += "\n";
    has_content = true;
  }

  if (!has_content) {
    tnef_log_msg("TNEF: Calendar file is empty, Skipping", 6);
    return;
  }

  // Wrap it up
  vcal_str += "END:VEVENT\n";
  vcal_str += "END:VCALENDAR\n";

  tnef_pack_handle_body_part(pkg, vcal_str, vcal_str.length, "text/calendar", listener);
}

// Capture the message-level properties an embedded message needs to be
// rebuilt as a real .eml (headers and body) in tnef_assemble_embedded_eml().
function tnef_pack_collect_metadata(pkg, mattrs) {
  for (var i = 0; mattrs && mattrs[i]; i++) {
    if (!mattrs[i].num_values || !mattrs[i].values)
      continue;
    switch (mattrs[i].name) {
      case MAPI_SUBJECT: pkg.subject = pkg.subject || mattrs[i].values[0]; break;
      case MAPI_SENDER_NAME: pkg.sender_name = pkg.sender_name || mattrs[i].values[0]; break;
      case MAPI_SENDER_EMAIL_ADDRESS: pkg.sender_email = pkg.sender_email || mattrs[i].values[0]; break;
      case MAPI_DISPLAY_TO: pkg.display_to = pkg.display_to || mattrs[i].values[0]; break;
      case MAPI_DISPLAY_CC: pkg.display_cc = pkg.display_cc || mattrs[i].values[0]; break;
      case MAPI_CLIENT_SUBMIT_TIME: pkg.submit_time = pkg.submit_time || mattrs[i].values[0]; break;
      case MAPI_MESSAGE_DELIVERY_TIME: pkg.delivery_time = pkg.delivery_time || mattrs[i].values[0]; break;
      case MAPI_BODY: pkg.body_text = pkg.body_text || mattrs[i].values[0]; break;
      case MAPI_INTERNET_CPID: pkg.internet_cpid = mattrs[i].values[0]; break;
      default: break;
    }
  }
}

// The entry point into this module. This parses an entire TNEF file.
export function tnef_parse(instrm, msg_header, listener, _prefs) {
  prefs = _prefs;

  var sig = 0;
  var key = 0;
  var pkg = null;

  tnef_log_msg("TNEF: Entering tnef_parse()", 6); //MKA
  tnef_log_msg("TNEF: new TnefPackage()", 6);
  pkg = new TnefPackage();
  pkg.msg_header = msg_header;

  // check that this is in fact a TNEF file
  sig = GETINT32(instrm.readByteArray(4));
  if (sig != TNEF_SIGNATURE) {
    tnef_log_msg("sig = " + sig + "\nSeems not to be a TNEF file\n", 8);
    return (null);
  }

  // Get the key
  key = GETINT16(instrm.readByteArray(2));
  tnef_log_msg("TNEF Key: " + to_hex(key, 2), 8);

  tnef_byte_pos = 6;

  // The rest of the file is a series of 'messages' and 'attachments'
  pkg.cur_attr = tnef_pack_read_object(pkg, instrm);
  if (pkg.cur_attr && tnef_attr_incomplete(pkg.cur_attr))
    return (pkg);
  while (pkg.cur_attr && tnef_pack_data_left(instrm)) {
    if (pkg.cur_attr.name == TNEF_ATTR_OEM_CODEPAGE) {
      pkg.code_page = GETINT32(pkg.cur_attr.buf);
      tnef_log_msg("TNEF: OEM Code Page = " + pkg.code_page, 7);
    }
    // This signals the beginning of a file
    if (pkg.cur_attr.name == TNEF_ATTR_ATTACH_REND_DATA) {
      if (pkg.cur_file) {
        tnef_file_notify(pkg.cur_file, listener, true);
        // Record the completed attachment's name only once the next attachment
        // starts. Pushing after every attribute lets an attachment collide with
        // its own interim name (AttachTitle vs the later AttachLongFilename
        // property) and append a spurious suffix such as "image001.png0".
        if (pkg.cur_file.name && pkg.cur_file.len > 0)
          pkg.files.push(pkg.cur_file.name);
      } else {
        tnef_log_msg("starting file sub-attachment", 7);
      }
      pkg.cur_file = new TnefFile(pkg);
    }
    // Add the data to our lists.
    switch (pkg.cur_attr.lvl_type) {
      case LVL_MESSAGE:
        if (pkg.cur_attr.name == TNEF_ATTR_BODY) {
          tnef_pack_handle_text_attr(pkg, pkg.cur_attr, listener);
        } else if (pkg.cur_attr.name == TNEF_ATTR_SUBJECT) {
          if (!pkg.subject)
            pkg.subject = String(pkg.cur_attr.buf).split("\0")[0];
        } else if (pkg.cur_attr.name == TNEF_ATTR_FROM) {
          if (!pkg.from)
            pkg.from = String(pkg.cur_attr.buf).split("\0")[0];
        } else if (pkg.cur_attr.name == TNEF_ATTR_DATE_SENT
          && pkg.cur_attr.type == TNEF_DATE && pkg.cur_attr.len >= 14) {
          if (!pkg.submit_time)
            pkg.submit_time = tnef_attr_parse_date(pkg.cur_attr);
        } else if (pkg.cur_attr.name == TNEF_ATTR_MESSAGE_CLASS) {
          pkg.msg_class = pkg.cur_attr.buf;
        } else if (pkg.cur_attr.name == TNEF_ATTR_MAPI_PROPS) {
          var mapi_attrs = mapi_attr_read(pkg.cur_attr.buf, pkg.cur_attr.len);

          if (mapi_attrs) {
            var has_contact_data = false;

            tnef_pack_collect_metadata(pkg, mapi_attrs);

            if (prefs["attach_raw_mapi"])
              tnef_pack_handle_mapi_attrs(pkg, mapi_attrs, listener);

            for (let i = 0; mapi_attrs[i]; i++) {
              switch (mapi_attrs[i].name) {
                case MAPI_BODY_HTML:
                  tnef_pack_handle_html_data(pkg, mapi_attrs[i], listener);
                  break;
                case MAPI_RTF_COMPRESSED:
                  tnef_pack_handle_rtf_data(pkg, mapi_attrs[i], listener);
                  break;
                default:
                  // cannot save attributes to file yet, since they are not attachment attributes
                  // tnef_file_add_mapi_attrs( pkg.cur_file, mapi_attrs );
                  break;
              }

              if (mapi_attrs[i].name > 0x3A00 && mapi_attrs[i].name <= 0x3AFF)
                has_contact_data = true;
            }

            // Message			"IPM"  "IPM.Microsoft Mail.Note"  "IPM.Note"
            // Meeting Request		"IPM.Microsoft Schedule.MtgReq"	  "IPM.Schedule.Meeting.Request"
            // Positive Meeting Response	"IPM.Microsoft Schedule.MtgRespP" "IPM.Schedule.Meeting.Resp.Pos"
            // Negative Meeting Response	"IPM.Microsoft Schedule.MtgRespN" "IPM.Schedule.Meeting.Resp.Neg"
            // Tentative Meeting Response	"IPM.Microsoft Schedule.MtgRespA" "IPM.Schedule.Meeting.Resp.Tent"
            // Meeting Cancellation	"IPM.Microsoft Schedule.MtgCncl"  "IPM.Schedule.Meeting.Canceled"
            // Non-delivery		"Report.IPM.Note.NDR"  "IPM.Microsoft Mail.Non-Delivery"
            // Read/Return Receipt	"Report.IPM.Note.RN"  "IPM.Microsoft Mail.Read Receipt"
            if (pkg.msg_class &&
              (pkg.msg_class.substring(0, 15) == "IPM.Appointment" ||
                pkg.msg_class.substring(0, 12) == "IPM.Schedule" ||
                pkg.msg_class.substring(0, 22) == "IPM.Microsoft Schedule"))
              tnef_pack_handle_appt_data(pkg, mapi_attrs, listener);

            if (has_contact_data)
              tnef_pack_handle_contact_data(pkg, mapi_attrs, listener);

            mapi_attrs = null;
          }
        }
        break;
      case LVL_ATTACHMENT:
        if (!pkg.cur_file)
          pkg.cur_file = new TnefFile(pkg);
        tnef_file_add_attr(pkg.cur_file, pkg.files, pkg.cur_attr, pkg, listener);
        break;
      default:
        tnef_log_msg("Invalid lvl type on attribute: " + pkg.cur_attr.lvl_type, 5);
        //return( 1 );
        break;
    }

    pkg.cur_attr = null;
    pkg.cur_attr = tnef_pack_read_object(pkg, instrm);
    if (pkg.cur_attr && tnef_attr_incomplete(pkg.cur_attr))
      return (pkg);
  }
  if (pkg.cur_file) {
    tnef_file_notify(pkg.cur_file, listener, true);
    pkg.cur_file = null;
  }
  if (pkg.cur_attr)
    pkg.cur_attr = null;

  return (pkg);
}

