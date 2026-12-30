/*
 * Reads the currently selected Outlook email directly via Office.js Mailbox API
 * (works in New Outlook, Outlook on the Web, Classic Outlook, Outlook on Mac,
 * and Shared Mailboxes without Microsoft Graph API).
 */

import type { ExtractedFile, ParsedEmail } from "./types";
import {
  deduplicateFileName,
  formatReadableDate,
  generateItemId,
  guessMimeType,
  normalizeContentId,
  sanitizeFileName,
} from "./utils";

function formatEmailAddress(details?: Office.EmailAddressDetails | null): string {
  if (!details) return "";
  const name = (details.displayName || "").trim();
  const email = (details.emailAddress || "").trim();
  if (name && email && name.toLowerCase() !== email.toLowerCase()) {
    return `${name} <${email}>`;
  }
  return email || name;
}

function formatEmailAddressList(list?: Office.EmailAddressDetails[] | null): string {
  if (!list || list.length === 0) return "";
  return list.map(formatEmailAddress).filter(Boolean).join("; ");
}

function getBodyAsync(
  item: Office.MessageRead,
  coercionType: Office.CoercionType
): Promise<string | null> {
  return new Promise((resolve) => {
    try {
      item.body.getAsync(coercionType, (result: Office.AsyncResult<string>) => {
        if (result.status === Office.AsyncResultStatus.Succeeded && result.value) {
          resolve(result.value);
        } else {
          resolve(null);
        }
      });
    } catch {
      resolve(null);
    }
  });
}

function getAttachmentContentAsync(
  item: Office.MessageRead,
  attachmentId: string
): Promise<Office.AttachmentContent | null> {
  return new Promise((resolve) => {
    try {
      if (typeof item.getAttachmentContentAsync !== "function") {
        resolve(null);
        return;
      }
      item.getAttachmentContentAsync(
        attachmentId,
        (result: Office.AsyncResult<Office.AttachmentContent>) => {
          if (result.status === Office.AsyncResultStatus.Succeeded && result.value) {
            resolve(result.value);
          } else {
            resolve(null);
          }
        }
      );
    } catch {
      resolve(null);
    }
  });
}

function base64ToUint8Array(base64: string): Uint8Array {
  const cleaned = base64.replace(/\s+/g, "");
  const binaryString = atob(cleaned);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i += 1) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes;
}

function registerInlineKeys(
  inlineImages: Map<string, string>,
  dataUrl: string,
  cid: string,
  name: string,
  attachmentId: string
): void {
  if (cid) {
    inlineImages.set(cid, dataUrl);
    try {
      const decoded = decodeURIComponent(cid).toLowerCase();
      if (decoded && decoded !== cid) {
        inlineImages.set(decoded, dataUrl);
      }
    } catch {
      // Ignore invalid URI sequences
    }
    const atIdx = cid.indexOf("@");
    if (atIdx > 0) {
      const localPart = cid.slice(0, atIdx);
      if (!inlineImages.has(localPart)) {
        inlineImages.set(localPart, dataUrl);
      }
    }
  }

  const lowerName = (name || "").trim().toLowerCase();
  if (lowerName && !inlineImages.has(lowerName)) {
    inlineImages.set(lowerName, dataUrl);
  }

  const lowerId = (attachmentId || "").trim().toLowerCase();
  if (lowerId && !inlineImages.has(lowerId)) {
    inlineImages.set(lowerId, dataUrl);
  }
}

function isReferencedAsCid(
  htmlBody: string | null,
  cid: string,
  name: string
): boolean {
  if (!htmlBody) return false;
  const lowerHtml = htmlBody.toLowerCase();
  if (cid && lowerHtml.includes(`cid:${cid}`)) return true;
  if (cid) {
    const atIdx = cid.indexOf("@");
    if (atIdx > 0 && lowerHtml.includes(`cid:${cid.slice(0, atIdx)}`)) {
      return true;
    }
  }
  const lowerName = (name || "").trim().toLowerCase();
  if (lowerName && lowerHtml.includes(`cid:${lowerName}`)) return true;
  return false;
}

/**
 * Extracts headers, HTML/text body, inline CID images, and binary file/email attachments
 * directly from the currently selected Outlook message.
 */
export async function readSelectedOutlookEmail(): Promise<ParsedEmail> {
  if (
    typeof Office === "undefined" ||
    !Office.context ||
    !Office.context.mailbox ||
    !Office.context.mailbox.item
  ) {
    throw new Error(
      "No Outlook email is currently selected. Open or select an email and click Refresh."
    );
  }

  const item = Office.context.mailbox.item as Office.MessageRead;

  const subject = (item.subject || "").trim() || "(No Subject)";
  const from = formatEmailAddress(item.from) || "Unknown sender";
  const to = formatEmailAddressList(item.to);
  const cc = formatEmailAddressList(item.cc);

  const rawDate = item.dateTimeCreated || item.dateTimeModified || null;
  const dateObj =
    rawDate && !Number.isNaN(new Date(rawDate).getTime()) ? new Date(rawDate) : null;
  const dateDisplay = formatReadableDate(dateObj);

  const htmlBody = await getBodyAsync(item, Office.CoercionType.Html);
  const textBody = htmlBody
    ? null
    : await getBodyAsync(item, Office.CoercionType.Text);

  const inlineImages = new Map<string, string>();
  const attachments: ExtractedFile[] = [];
  const usedNames = new Set<string>();

  const itemAttachments = Array.isArray(item.attachments) ? item.attachments : [];

  for (const att of itemAttachments) {
    try {
      if (att.attachmentType === Office.MailboxEnums.AttachmentType.Cloud) {
        continue;
      }

      const contentObj = await getAttachmentContentAsync(item, att.id);
      if (!contentObj || !contentObj.content) {
        continue;
      }

      let rawName = (att.name || "").trim() || `attachment_${attachments.length + 1}`;
      let bytes: Uint8Array;
      let mimeType = guessMimeType(rawName);

      const format = String(contentObj.format || "").toLowerCase();
      if (format === "base64") {
        bytes = base64ToUint8Array(contentObj.content);
        if (
          att.attachmentType === Office.MailboxEnums.AttachmentType.Item &&
          !rawName.toLowerCase().endsWith(".msg") &&
          !rawName.toLowerCase().endsWith(".eml")
        ) {
          rawName = `${rawName}.eml`;
          mimeType = "message/rfc822";
        }
      } else if (format === "eml") {
        bytes = new TextEncoder().encode(contentObj.content);
        if (!rawName.toLowerCase().endsWith(".eml")) {
          rawName = `${rawName}.eml`;
        }
        mimeType = "message/rfc822";
      } else if (format === "icalendar") {
        bytes = new TextEncoder().encode(contentObj.content);
        if (!rawName.toLowerCase().endsWith(".ics")) {
          rawName = `${rawName}.ics`;
        }
        mimeType = "text/calendar";
      } else {
        continue;
      }

      if (bytes.byteLength === 0) {
        continue;
      }

      const rawCid = (att as unknown as { contentId?: string }).contentId || "";
      const cid = normalizeContentId(rawCid);
      const isInlineImage =
        mimeType.startsWith("image/") &&
        (Boolean(att.isInline) || isReferencedAsCid(htmlBody, cid, rawName));

      if (isInlineImage) {
        const b64 =
          format === "base64"
            ? contentObj.content.replace(/\s+/g, "")
            : btoa(String.fromCharCode.apply(null, Array.from(bytes)));
        const dataUrl = `data:${mimeType};base64,${b64}`;
        registerInlineKeys(inlineImages, dataUrl, cid, rawName, att.id);
        continue;
      }

      const safeName = deduplicateFileName(sanitizeFileName(rawName), usedNames);
      const blob = new Blob([bytes as Uint8Array<ArrayBuffer>], { type: mimeType });

      attachments.push({
        id: generateItemId("att"),
        name: safeName,
        mimeType,
        size: blob.size,
        blob,
        kind: "attachment",
      });
    } catch {
      // Skip unsupported or unreadable attachment without blocking the email PDF
    }
  }

  return {
    subject,
    from,
    to,
    cc,
    dateDisplay,
    dateObj,
    htmlBody,
    textBody,
    inlineImages,
    attachments,
  };
}
