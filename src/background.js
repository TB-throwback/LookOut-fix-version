import { TnefExtractor } from "/scripts/lookout.mjs";
import * as storage from "./scripts/storage.mjs";
import {
  isJunkMessage,
  isTnefCandidate,
  partitionDecodedFiles,
  shouldShowJunkWarning,
} from "./scripts/message-logic.mjs";

// Load Junk message warning
await browser.scripting.messageDisplay.registerScripts([
  {
    id: "lookout-junk-tnef-warning",
    js: ["message-content-script.js"],
  },
]);


async function showJunkWarning(tab) {
  let message = browser.i18n.getMessage("junk_tnef_warning");
  for (let attempt = 0; attempt < 10; attempt++) {
    try {
      await browser.tabs.sendMessage(tab.id, {
        command: "showJunkTnefWarning",
        message,
      });
      return;
    } catch (error) {
      if (attempt == 9) {
        console.error(
          "LookOut: unable to show Junk TNEF warning",
          error
        );
        return;
      }

      await new Promise(resolve => setTimeout(resolve, 50));
    }
  }
}

/*
 * TNEF bodies are often in a legacy codepage (e.g. windows-1252), so
 * File.text() (always UTF-8) would produce replacement characters.
 * Prefer strict UTF-8, then a charset declared in the HTML, then
 * windows-1252.
 */
async function decodeTnefBody(file) {
  const bytes = new Uint8Array(await file.arrayBuffer());
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
  } catch (e) {
    // Not valid UTF-8, try the declared charset.
  }
  const head = new TextDecoder("windows-1252").decode(bytes.subarray(0, 4096));
  const match = head.match(/charset\s*=\s*["']?([\w:.-]+)/i);
  if (match && !/^utf-?8$/i.test(match[1])) {
    try {
      return new TextDecoder(match[1]).decode(bytes);
    } catch (e) {
      // Unknown label, fall through.
    }
  }
  return new TextDecoder("windows-1252").decode(bytes);
}

async function showMessageBody(tab, html) {
  for (let attempt = 0; attempt < 10; attempt++) {
    try {
      await browser.tabs.sendMessage(tab.id, {
        command: "replaceMessageBody",
        html,
      });
      return;
    } catch (error) {
      if (attempt == 9) {
        console.error(
          "LookOut: unable to replace message body",
          error
        );
        return;
      }

      await new Promise(resolve => setTimeout(resolve, 50));
    }
  }
}

async function handleMessage(tab, message) {
  // Get the current prefs.
  let prefs = await storage.getPrefs();

  if (isJunkMessage(message)) {
    console.log("LookOut: TNEF processing cancelled for junk message");

    // Junk messages are always skipped; the warning can be turned off.
    if (shouldShowJunkWarning(prefs)) {
      await showJunkWarning(tab);
    }

    return;
  }

  // Read attachments of the message.
  let attachments = await browser.Attachment.listAttachments(tab.id);

  let removedParts = [];
  let tnefAttachments = [];
  let calendarInvitations = [];
  let messageBody = null;

  const existingPartNames = new Set(attachments.map((a) => a.partName));

  for (let attachment of attachments) {
    if (!isTnefCandidate(attachment, prefs)) {
      continue;
    }

    let file = await browser.Attachment.getAttachmentFile(
      tab.id,
      attachment.partName
    );

    let tnefExtractor = new TnefExtractor();
    let tnefFiles = await tnefExtractor.parse(file, null, prefs);

    const partition = partitionDecodedFiles(tnefFiles, {
      partNamePrefix: attachment.partName,
      existingPartNames,
      replaceBody: prefs["replace_body"],
    });

    /*
     * TNEF can contain the original HTML message body. Keep the decoded body
     * separate so it can replace the body Thunderbird displayed from the MIME
     * message.
     */
    if (partition.bodyFile) {
      try {
        messageBody = await decodeTnefBody(partition.bodyFile);
      } catch (error) {
        console.error("LookOut: unable to read TNEF message body", error);
      }
    }

    /*
     * Keep adding the decoded files as attachments, including any iCalendar
     * part, so it stays available even if the calendar integration cannot
     * process it.
     */
    tnefAttachments = tnefAttachments.concat(partition.attachments);
    calendarInvitations = calendarInvitations.concat(
      partition.calendarInvitations
    );

    if (tnefFiles.length > 0 && prefs["remove_winmail_dat"]) {
      removedParts.push(attachment.partName);
    }
  }

  /*
   * Remove winmail.dat before adding the decoded attachments, as before.
   */
  if (removedParts.length > 0) {
    await browser.Attachment.removeAttachments(tab.id, removedParts);
  }

  /*
   * Add the decoded TNEF attachments.
   */
  if (tnefAttachments.length > 0) {
    await browser.Attachment.addAttachments(
      tab.id,
      tnefAttachments
    );
  }

  /*
   * Replace the displayed message body if TNEF contained
   * body_part0.html.
   */
   if (messageBody !== null) {
    await showMessageBody(tab, messageBody);
  }

  /*
   * Now expose decoded calendar data to Thunderbird's existing iMIP
   * processing pipeline.
   *
   * This must happen after TNEF decoding because Thunderbird's MIME parser
   * never sees the calendar part hidden inside winmail.dat.
   */
  for (let invitation of calendarInvitations) {
    try {
      await browser.Attachment.handleCalendarInvitation(
        tab.id,
        invitation.file,
        invitation.partName
      );
    } catch (error) {
      console.error(
        "LookOut: unable to process decoded calendar invitation",
        invitation.partName,
        error
      );
    }
  }
}

// Handle all displayed messages.
let tabs = (await browser.tabs.query({}))
  .filter(t => ["messageDisplay", "mail"].includes(t.type));

for (let tab of tabs) {
  let message = await browser.messageDisplay.getDisplayedMessage(tab.id);

  // Do not await this but just fire all requests in parallel
  // and let them finish on their own.
  if (message) {
    handleMessage(tab, message);
  }
}

browser.messageDisplay.onMessageDisplayed.addListener(handleMessage);
