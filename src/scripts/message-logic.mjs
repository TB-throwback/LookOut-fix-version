/**
 * Pure message-handling decisions extracted from background.js.
 *
 * Keeping these in a plain module (no browser APIs) means the decoded-output
 * planning can be unit-tested and used to validate the integration-scenario
 * expectations, instead of relying on the extension running in Thunderbird.
 */

/**
 * A message is junk if Thunderbird flagged it, or if it lives in a folder whose
 * special use is Junk.
 */
export function isJunkMessage(message) {
  return Boolean(
    message?.junk || message?.folder?.specialUse?.includes("junk"),
  );
}

/**
 * Whether the Junk warning notification should be shown. Junk messages are
 * always skipped; this only controls the notification.
 */
export function shouldShowJunkWarning(prefs) {
  return prefs?.junk_warning !== false;
}

/**
 * Whether an attachment should be treated as a TNEF (winmail.dat) candidate.
 * In strict mode only the winmail.dat name or the ms-tnef content type qualify.
 */
export function isTnefCandidate(attachment, prefs) {
  return (
    attachment.name === "winmail.dat" ||
    attachment.contentType === "application/ms-tnef" ||
    !prefs["strict_contenttype"]
  );
}

/**
 * Split the files decoded from one TNEF attachment into the parts the
 * background script acts on.
 *
 * @param {Array<{name: string, type?: string, size?: number}>} decodedFiles
 * @param {object} [options]
 * @param {string} [options.partNamePrefix] Prefix used to build each part name
 *   (`<prefix>.<index+1>`), matching the message's existing part names.
 * @param {Set<string>} [options.existingPartNames] Part names already present
 *   on the message; decoded files matching one are skipped.
 * @param {boolean} [options.replaceBody] When true, a `body_part_0.html` file
 *   is returned as `bodyFile` (to replace the displayed body) instead of being
 *   attached. Defaults to false.
 * @returns {{
 *   bodyFile: object|null,
 *   attachments: Array<{contentType: string, name: string, size: number, partName: string, file: object}>,
 *   calendarInvitations: Array<{file: object, partName: string}>,
 * }}
 */
export function partitionDecodedFiles(
  decodedFiles,
  { partNamePrefix = "", existingPartNames = new Set(), replaceBody = false } = {},
) {
  let bodyFile = null;
  const attachments = [];
  const calendarInvitations = [];

  decodedFiles.forEach((file, index) => {
    const partName = `${partNamePrefix}.${index + 1}`;

    // Skip anything the message already exposes with that part name.
    if (existingPartNames.has(partName)) {
      return;
    }

    // The decoded HTML body replaces the displayed body rather than becoming
    // an attachment, when replace_body is on.
    if (file.name === "body_part_0.html" && replaceBody) {
      bodyFile = file;
      return;
    }

    const contentType = (file.type || "").toLowerCase().split(";")[0].trim();
    if (contentType === "text/calendar") {
      calendarInvitations.push({ file, partName });
    }

    // The calendar part is also kept as a normal attachment, so it stays
    // available even if the calendar integration cannot process it.
    attachments.push({
      contentType: file.type,
      name: file.name,
      size: file.size,
      partName,
      file,
    });
  });

  return { bodyFile, attachments, calendarInvitations };
}
