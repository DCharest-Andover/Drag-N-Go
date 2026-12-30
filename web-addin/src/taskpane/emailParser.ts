/*
 * Local email parsers for:
 *  - .eml files (New Outlook / Outlook on the Web / standard RFC 5322) via postal-mime
 *  - .msg files (Classic Outlook on Windows) via @kenjiuno/msgreader
 *    including RTF-encapsulated HTML (\fromhtml1) extraction for full Classic Outlook fidelity.
 */

import PostalMime, { type Address as PostalAddress } from "postal-mime";
import MsgReader, { type FieldsData } from "@kenjiuno/msgreader";
import { decompressRTF } from "@kenjiuno/decompressrtf";
import type { ExtractedFile, ParsedEmail } from "./types";
import {
  deduplicateFileName,
  formatReadableDate,
  generateItemId,
  guessMimeType,
  normalizeContentId,
  sanitizeFileName,
  uint8ArrayToBase64,
} from "./utils";

// OLE2 Compound File Binary magic header used by Outlook .msg files: D0 CF 11 E0 A1 B1 1A E1
const MSG_MAGIC = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];

export function isOle2Binary(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < MSG_MAGIC.length) return false;
  const view = new Uint8Array(buffer, 0, MSG_MAGIC.length);
  for (let i = 0; i < MSG_MAGIC.length; i += 1) {
    if (view[i] !== MSG_MAGIC[i]) return false;
  }
  return true;
}

export function detectEmailFormat(
  filename: string,
  mimeType: string,
  buffer: ArrayBuffer
): "eml" | "msg" | "other" {
  const lowerName = (filename || "").toLowerCase();
  const lowerMime = (mimeType || "").toLowerCase();

  if (lowerName.endsWith(".msg") || lowerMime.includes("ms-outlook")) {
    return "msg";
  }

  if (
    lowerName.endsWith(".eml") ||
    lowerMime === "message/rfc822" ||
    lowerMime.includes("rfc822")
  ) {
    return "eml";
  }

  // Only sniff OLE2 as .msg if extension is missing/unknown (don't confuse .doc / .xls!)
  if (
    !lowerName.endsWith(".doc") &&
    !lowerName.endsWith(".xls") &&
    !lowerName.endsWith(".ppt") &&
    isOle2Binary(buffer)
  ) {
    return "msg";
  }

  return "other";
}

function formatPostalAddress(addr: PostalAddress | undefined): string {
  if (!addr) return "";
  if ("group" in addr && Array.isArray(addr.group)) {
    const members = addr.group.map((m) => formatPostalAddress(m)).filter(Boolean);
    return addr.name ? `${addr.name}: ${members.join(", ")}` : members.join(", ");
  }
  const name = (addr.name || "").trim();
  const address = (addr.address || "").trim();
  if (name && address && name.toLowerCase() !== address.toLowerCase()) {
    return `${name} <${address}>`;
  }
  return address || name;
}

function formatPostalAddressList(list: PostalAddress[] | undefined): string {
  if (!list || list.length === 0) return "";
  return list.map(formatPostalAddress).filter(Boolean).join("; ");
}

function toUint8Array(
  content: ArrayBuffer | Uint8Array | string | undefined
): Uint8Array | null {
  if (!content) return null;
  if (content instanceof Uint8Array) return content;
  if (content instanceof ArrayBuffer) return new Uint8Array(content);
  if (typeof content === "string") return new TextEncoder().encode(content);
  return null;
}

function registerInlineImageKeys(
  inlineImages: Map<string, string>,
  dataUrl: string,
  cid: string,
  filename?: string | null
): void {
  if (cid) {
    inlineImages.set(cid, dataUrl);
    try {
      const decoded = decodeURIComponent(cid).toLowerCase();
      if (decoded && decoded !== cid) {
        inlineImages.set(decoded, dataUrl);
      }
    } catch {
      // Ignore malformed URI sequences
    }
    const atIndex = cid.indexOf("@");
    if (atIndex > 0) {
      const localPart = cid.slice(0, atIndex);
      if (!inlineImages.has(localPart)) {
        inlineImages.set(localPart, dataUrl);
      }
    }
  }
  if (filename) {
    const lowerName = filename.trim().toLowerCase();
    if (lowerName && !inlineImages.has(lowerName)) {
      inlineImages.set(lowerName, dataUrl);
    }
  }
}

function isCidReferencedInHtml(
  htmlBody: string | null,
  cid: string,
  filename?: string | null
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
  if (filename) {
    const lowerName = filename.trim().toLowerCase();
    if (lowerName && lowerHtml.includes(`cid:${lowerName}`)) return true;
  }
  return false;
}

function isLikelyInlineCidImage(
  htmlBody: string | null,
  cid: string,
  mimeType: string,
  disposition: string | null,
  filename?: string | null,
  related?: boolean,
  hidden?: boolean
): boolean {
  if (hidden) return true;
  if (related) return true;
  if (isCidReferencedInHtml(htmlBody, cid, filename)) return true;
  if (disposition === "inline" && mimeType.startsWith("image/") && cid) {
    return true;
  }
  return false;
}

/**
 * Parses a raw .eml file buffer using postal-mime.
 */
export async function parseEmlBuffer(buffer: ArrayBuffer): Promise<ParsedEmail> {
  const email = await PostalMime.parse(buffer, {
    attachmentEncoding: "arraybuffer",
    rfc822Attachments: true,
  });

  const subject = (email.subject || "").trim() || "(No Subject)";
  const from = formatPostalAddress(email.from) || "Unknown sender";
  const to = formatPostalAddressList(email.to);
  const cc = formatPostalAddressList(email.cc);

  let dateObj: Date | null = null;
  if (email.date) {
    const parsed = new Date(email.date);
    if (!Number.isNaN(parsed.getTime())) {
      dateObj = parsed;
    }
  }
  const dateDisplay = formatReadableDate(dateObj, email.date);

  const htmlBody = email.html || null;
  const textBody = email.text || null;

  const inlineImages = new Map<string, string>();
  const attachments: ExtractedFile[] = [];
  const usedNames = new Set<string>();

  for (const att of email.attachments || []) {
    try {
      const bytes = toUint8Array(att.content);
      const cid = normalizeContentId(att.contentId);
      const mimeType =
        (att.mimeType || "").toLowerCase() || guessMimeType(att.filename || "");
      const isInlineOrCid = isLikelyInlineCidImage(
        htmlBody,
        cid,
        mimeType,
        att.disposition,
        att.filename,
        att.related
      );

      if (!bytes || bytes.byteLength === 0) {
        continue;
      }

      if (mimeType.startsWith("image/") && (cid || isInlineOrCid)) {
        try {
          const b64 = uint8ArrayToBase64(bytes);
          const dataUrl = `data:${mimeType};base64,${b64}`;
          registerInlineImageKeys(inlineImages, dataUrl, cid, att.filename);
        } catch {
          // Ignore broken inline image encoding
        }
      }

      if (isInlineOrCid && mimeType.startsWith("image/")) {
        continue;
      }

      if (att.disposition === "inline" && !att.filename) {
        continue;
      }

      const defaultExt = mimeType === "message/rfc822" ? ".eml" : "";
      const rawName =
        att.filename || `attachment_${attachments.length + 1}${defaultExt}`;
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
      // Skip malformed attachment part without failing the whole email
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

function cleanExchangeAddress(address: string | undefined): string {
  const val = (address || "").trim();
  if (!val || val.startsWith("/") || val.toUpperCase().startsWith("EX:")) {
    return "";
  }
  return val;
}

function formatMsgSender(data: FieldsData): string {
  const name = (data.senderName || "").trim();
  const email =
    cleanExchangeAddress(data.senderSmtpAddress) ||
    cleanExchangeAddress(data.sentRepresentingSmtpAddress) ||
    cleanExchangeAddress(data.creatorSMTPAddress) ||
    cleanExchangeAddress(data.senderEmail);

  if (name && email && name.toLowerCase() !== email.toLowerCase()) {
    return `${name} <${email}>`;
  }
  return email || name || "Unknown sender";
}

function formatMsgRecipients(
  recipients: FieldsData[] | undefined,
  targetType: "to" | "cc"
): string {
  if (!recipients || recipients.length === 0) return "";
  return recipients
    .filter((r) => (r.recipType || "to") === targetType)
    .map((r) => {
      const name = (r.name || "").trim();
      const email =
        cleanExchangeAddress(r.smtpAddress) || cleanExchangeAddress(r.email);
      if (name && email && name.toLowerCase() !== email.toLowerCase()) {
        return `${name} <${email}>`;
      }
      return email || name;
    })
    .filter(Boolean)
    .join("; ");
}

function extractDateFromTransportHeaders(headers: string | undefined): string | null {
  if (!headers) return null;
  const match = headers.match(/^Date:\s*(.+)$/im);
  return match ? match[1].trim() : null;
}

function mapCodepageToDecoderLabel(codepage?: number): string {
  switch (codepage) {
    case 65001:
      return "utf-8";
    case 1252:
    case 28591:
      return "windows-1252";
    case 1250:
      return "windows-1250";
    case 1251:
      return "windows-1251";
    case 1253:
      return "windows-1253";
    case 1254:
      return "windows-1254";
    case 1255:
      return "windows-1255";
    case 1256:
      return "windows-1256";
    case 932:
      return "shift_jis";
    case 936:
      return "gbk";
    case 949:
      return "euc-kr";
    case 950:
      return "big5";
    default:
      return "utf-8";
  }
}

export function decodeBytesWithCodepage(bytes: Uint8Array, codepage?: number): string {
  const label = mapCodepageToDecoderLabel(codepage);
  try {
    return new TextDecoder(label, { fatal: false }).decode(bytes);
  } catch {
    return new TextDecoder("utf-8", { fatal: false }).decode(bytes);
  }
}

/**
 * Extracts original HTML encapsulated inside RTF (\fromhtml1 per MS-OXRTFEX).
 */
export function extractHtmlFromRtfString(rtf: string, codepage = 1252): string | null {
  if (!rtf.includes("\\fromhtml1")) {
    return null;
  }

  const out: string[] = [];
  const len = rtf.length;
  let i = 0;
  let inHtmlRtf = false;

  interface GroupState {
    ignore: boolean;
    inHtmlTag: boolean;
    savedHtmlRtf: boolean;
  }
  const stack: GroupState[] = [];

  const isIgnored = (): boolean => stack.some((s) => s.ignore);
  const isInHtmlTag = (): boolean => stack.some((s) => s.inHtmlTag);

  const IGNORED_DESTINATIONS = new Set([
    "fonttbl",
    "colortbl",
    "stylesheet",
    "info",
    "pict",
    "object",
    "header",
    "footer",
    "listtable",
    "listoverridetable",
    "mhtmltag",
    "pntext",
    "htmlrtf",
  ]);

  while (i < len) {
    const ch = rtf[i];

    if (ch === "{") {
      stack.push({
        ignore: isIgnored(),
        inHtmlTag: false,
        savedHtmlRtf: inHtmlRtf,
      });
      i += 1;

      if (rtf[i] === "\\" && rtf[i + 1] === "*" && rtf[i + 2] === "\\") {
        const destStart = i + 3;
        let destEnd = destStart;
        while (destEnd < len && /[a-zA-Z]/.test(rtf[destEnd])) destEnd += 1;
        const dest = rtf.slice(destStart, destEnd).toLowerCase();
        let after = destEnd;
        if (rtf[after] === "-") after += 1;
        while (after < len && /[0-9]/.test(rtf[after])) after += 1;
        if (rtf[after] === " ") after += 1;

        const top = stack[stack.length - 1];
        if (dest === "htmltag") {
          top.inHtmlTag = true;
          top.ignore = false;
          i = after;
        } else {
          top.ignore = true;
          i = after;
        }
      } else if (rtf[i] === "\\") {
        const destStart = i + 1;
        let destEnd = destStart;
        while (destEnd < len && /[a-zA-Z]/.test(rtf[destEnd])) destEnd += 1;
        const dest = rtf.slice(destStart, destEnd).toLowerCase();
        if (IGNORED_DESTINATIONS.has(dest)) {
          stack[stack.length - 1].ignore = true;
        }
      }
      continue;
    }

    if (ch === "}") {
      const popped = stack.pop();
      if (popped) inHtmlRtf = popped.savedHtmlRtf;
      i += 1;
      continue;
    }

    if (ch === "\r" || ch === "\n") {
      i += 1;
      continue;
    }

    if (ch === "\\") {
      const next = rtf[i + 1];
      if (!next) break;

      if (next === "\\" || next === "{" || next === "}") {
        if (!isIgnored() && (!inHtmlRtf || isInHtmlTag())) out.push(next);
        i += 2;
        continue;
      }

      if (next === "'" && i + 3 < len) {
        const byteVal = parseInt(rtf.slice(i + 2, i + 4), 16);
        if (!Number.isNaN(byteVal) && !isIgnored() && (!inHtmlRtf || isInHtmlTag())) {
          out.push(decodeBytesWithCodepage(new Uint8Array([byteVal]), codepage));
        }
        i += 4;
        continue;
      }

      if (next === "~") {
        if (!isIgnored() && (!inHtmlRtf || isInHtmlTag())) out.push("&nbsp;");
        i += 2;
        continue;
      }

      if (next === "\r" || next === "\n") {
        i += 2;
        continue;
      }

      if (/[a-zA-Z]/.test(next)) {
        let wordEnd = i + 1;
        while (wordEnd < len && /[a-zA-Z]/.test(rtf[wordEnd])) wordEnd += 1;
        const word = rtf.slice(i + 1, wordEnd).toLowerCase();

        let paramStart = wordEnd;
        if (rtf[paramStart] === "-") paramStart += 1;
        let paramEnd = paramStart;
        while (paramEnd < len && /[0-9]/.test(rtf[paramEnd])) paramEnd += 1;
        const hasParam = paramEnd > wordEnd;
        const param = hasParam ? parseInt(rtf.slice(wordEnd, paramEnd), 10) : NaN;

        i = paramEnd;
        if (rtf[i] === " ") i += 1;

        if (word === "htmlrtf") {
          inHtmlRtf = param !== 0;
        } else if (!isIgnored() && (!inHtmlRtf || isInHtmlTag())) {
          if (word === "par" || word === "line") out.push("\r\n");
          else if (word === "tab") out.push("\t");
          else if (word === "u" && !Number.isNaN(param)) {
            const codeUnit = param < 0 ? param + 65536 : param;
            out.push(String.fromCharCode(codeUnit));
            if (rtf[i] === "\\" && rtf[i + 1] === "'") i += 4;
            else if (i < len && rtf[i] !== "{" && rtf[i] !== "}") i += 1;
          } else if (word === "lquote") out.push("\u2018");
          else if (word === "rquote") out.push("\u2019");
          else if (word === "ldblquote") out.push("\u201c");
          else if (word === "rdblquote") out.push("\u201d");
          else if (word === "endash") out.push("\u2013");
          else if (word === "emdash") out.push("\u2014");
        }
        continue;
      }

      i += 2;
      continue;
    }

    if (!isIgnored() && (!inHtmlRtf || isInHtmlTag())) out.push(ch);
    i += 1;
  }

  const html = out.join("").trim();
  return html.length > 0 ? html : null;
}

function extractHtmlFromCompressedRtf(
  compressedRtf: Uint8Array | undefined,
  codepage?: number
): string | null {
  if (!compressedRtf || compressedRtf.byteLength < 16) {
    return null;
  }
  try {
    const decompressedBytes = decompressRTF(Array.from(compressedRtf));
    const rtf = decodeBytesWithCodepage(new Uint8Array(decompressedBytes), codepage || 1252);
    return extractHtmlFromRtfString(rtf, codepage || 1252);
  } catch {
    return null;
  }
}

/**
 * Parses a Classic Outlook .msg file buffer using @kenjiuno/msgreader.
 */
export function parseMsgBuffer(buffer: ArrayBuffer): ParsedEmail {
  const msgReader = new MsgReader(buffer);
  const fileData = msgReader.getFileData();

  if (fileData.error) {
    throw new Error(`Unable to parse .msg file: ${fileData.error}`);
  }

  const subject =
    (fileData.subject || fileData.normalizedSubject || "").trim() || "(No Subject)";
  const from = formatMsgSender(fileData);
  const to = formatMsgRecipients(fileData.recipients, "to");
  const cc = formatMsgRecipients(fileData.recipients, "cc");

  const rawDate =
    fileData.clientSubmitTime ||
    fileData.messageDeliveryTime ||
    fileData.creationTime ||
    extractDateFromTransportHeaders(fileData.headers) ||
    undefined;

  let dateObj: Date | null = null;
  if (rawDate) {
    const parsed = new Date(rawDate);
    if (!Number.isNaN(parsed.getTime())) {
      dateObj = parsed;
    }
  }
  const dateDisplay = formatReadableDate(dateObj, rawDate);

  const codepage = fileData.internetCodepage || fileData.messageCodepage;

  let htmlBody: string | null = null;
  if (typeof fileData.bodyHtml === "string" && fileData.bodyHtml.trim()) {
    htmlBody = fileData.bodyHtml;
  } else if (fileData.html && fileData.html.byteLength > 0) {
    htmlBody = decodeBytesWithCodepage(fileData.html, codepage);
  } else if (fileData.compressedRtf && fileData.compressedRtf.byteLength > 0) {
    htmlBody = extractHtmlFromCompressedRtf(fileData.compressedRtf, codepage);
  }

  const textBody =
    typeof fileData.body === "string" && fileData.body.trim() ? fileData.body : null;

  const inlineImages = new Map<string, string>();
  const attachments: ExtractedFile[] = [];
  const usedNames = new Set<string>();

  for (const attMeta of fileData.attachments || []) {
    try {
      const attData = msgReader.getAttachment(attMeta);
      const bytes = attData?.content;
      if (!bytes || bytes.byteLength === 0) {
        continue;
      }

      const rawFileName =
        attData.fileName ||
        attMeta.fileName ||
        attMeta.fileNameShort ||
        attMeta.name ||
        `attachment_${attachments.length + 1}${attMeta.extension || ""}`;

      const mimeType = guessMimeType(rawFileName);
      const cid = normalizeContentId(attMeta.pidContentId);
      const referencedInHtml = isCidReferencedInHtml(htmlBody, cid, rawFileName);
      const isInlineOrCid = isLikelyInlineCidImage(
        htmlBody,
        cid,
        mimeType,
        attMeta.attachmentHidden ? "inline" : null,
        rawFileName,
        referencedInHtml,
        attMeta.attachmentHidden
      );

      if (mimeType.startsWith("image/") && (cid || isInlineOrCid)) {
        try {
          const b64 = uint8ArrayToBase64(bytes);
          const dataUrl = `data:${mimeType};base64,${b64}`;
          registerInlineImageKeys(inlineImages, dataUrl, cid, rawFileName);
        } catch {
          // Ignore broken inline image encoding
        }
      }

      if (isInlineOrCid && mimeType.startsWith("image/")) {
        continue;
      }

      const safeName = deduplicateFileName(sanitizeFileName(rawNameFallback(rawFileName, attMeta)), usedNames);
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
      // Skip unreadable/corrupted attachment without aborting email conversion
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

function rawNameFallback(rawFileName: string, attMeta: FieldsData): string {
  if (rawFileName.includes(".")) return rawFileName;
  if (attMeta.dataType === "attachment" && attMeta.innerMsgContent) {
    return `${rawFileName}.msg`;
  }
  return rawFileName;
}
