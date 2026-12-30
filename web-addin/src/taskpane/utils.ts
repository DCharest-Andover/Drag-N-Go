/*
 * Utility helpers for safe Windows/cross-platform filename sanitization,
 * formatting, and MIME type detection.
 */

const WINDOWS_INVALID_CHARS = /[\\/:*?"<>|\u0000-\u001f]/g;
const WINDOWS_RESERVED_NAMES = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;

/**
 * Sanitizes a folder name or filename segment so it is safe on Windows, macOS, and Linux.
 * Preserves spaces, strips \ / : * ? " < > | and control characters, collapses whitespace,
 * and trims leading/trailing spaces and periods.
 */
export function sanitizePathSegment(
  raw: string | null | undefined,
  fallback = "Untitled",
  maxLength = 80
): string {
  let cleaned = (raw || "")
    .replace(WINDOWS_INVALID_CHARS, " ")
    .replace(/\s+/g, " ")
    .trim();

  cleaned = cleaned.replace(/[. ]+$/, "").replace(/^[. ]+/, "");

  if (cleaned.length > maxLength) {
    cleaned = cleaned.slice(0, maxLength).replace(/[. ]+$/, "");
  }

  if (!cleaned || WINDOWS_RESERVED_NAMES.test(cleaned)) {
    return fallback;
  }

  return cleaned;
}

/**
 * Sanitizes a filename while preserving its extension cleanly.
 */
export function sanitizeFileName(
  raw: string | null | undefined,
  fallback = "attachment.bin",
  maxBaseLength = 80
): string {
  const trimmed = (raw || "").trim();
  if (!trimmed) {
    return fallback;
  }

  const lastDot = trimmed.lastIndexOf(".");
  if (lastDot > 0 && lastDot < trimmed.length - 1) {
    const rawBase = trimmed.slice(0, lastDot);
    const rawExt = trimmed.slice(lastDot + 1);
    const safeExt = rawExt
      .replace(WINDOWS_INVALID_CHARS, "")
      .replace(/[^a-zA-Z0-9_-]/g, "")
      .slice(0, 16);
    const safeBase = sanitizePathSegment(rawBase, "file", maxBaseLength);
    return safeExt ? `${safeBase}.${safeExt}` : safeBase;
  }

  return sanitizePathSegment(trimmed, fallback, maxBaseLength);
}

/**
 * Returns the lowercase file extension (without dot) or empty string.
 */
export function getFileExtension(filename: string): string {
  const lastDot = filename.lastIndexOf(".");
  if (lastDot <= 0 || lastDot === filename.length - 1) {
    return "";
  }
  return filename.slice(lastDot + 1).trim().toLowerCase();
}

/**
 * Replaces a filename's extension with a new extension (e.g. "report.docx" -> "report.pdf").
 */
export function replaceFileExtension(filename: string, newExt: string): string {
  const cleanExt = newExt.replace(/^\.+/, "");
  const lastDot = filename.lastIndexOf(".");
  const base =
    lastDot > 0 ? filename.slice(0, lastDot) : filename;
  return `${sanitizePathSegment(base, "Converted File", 80)}.${cleanExt}`;
}

/**
 * Builds a clean folder/PDF base name from the original email subject (no date prefix),
 * preserving spaces and stripping Windows-invalid characters.
 */
export function buildEmailBaseName(subject: string | null | undefined): string {
  return sanitizePathSegment(subject, "Untitled Email", 80);
}

/**
 * Deduplicates a filename against an already-used set (case-insensitive for Windows).
 */
export function deduplicateFileName(
  fileName: string,
  usedLowerNames: Set<string>
): string {
  const lower = fileName.toLowerCase();
  if (!usedLowerNames.has(lower)) {
    usedLowerNames.add(lower);
    return fileName;
  }

  const lastDot = fileName.lastIndexOf(".");
  const base = lastDot > 0 ? fileName.slice(0, lastDot) : fileName;
  const ext = lastDot > 0 ? fileName.slice(lastDot) : "";

  let counter = 2;
  while (counter < 1000) {
    const candidate = `${base} (${counter})${ext}`;
    if (!usedLowerNames.has(candidate.toLowerCase())) {
      usedLowerNames.add(candidate.toLowerCase());
      return candidate;
    }
    counter += 1;
  }

  const unique = `${base} (${Date.now()})${ext}`;
  usedLowerNames.add(unique.toLowerCase());
  return unique;
}

export function formatFileSize(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) return "0 B";
  if (bytes < 1024) return `${bytes} B`;
  const kb = bytes / 1024;
  if (kb < 1024) return `${kb.toFixed(kb >= 100 ? 0 : 1)} KB`;
  const mb = kb / 1024;
  return `${mb.toFixed(mb >= 100 ? 0 : 2)} MB`;
}

export function escapeHtml(input: string): string {
  return input
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

export function generateItemId(prefix: string): string {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
}

export function uint8ArrayToBase64(bytes: Uint8Array): string {
  const chunkSize = 0x8000;
  const parts: string[] = [];
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const slice = bytes.subarray(i, i + chunkSize);
    parts.push(String.fromCharCode.apply(null, Array.from(slice)));
  }
  return btoa(parts.join(""));
}

const MIME_BY_EXT: Record<string, string> = {
  pdf: "application/pdf",
  doc: "application/msword",
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  rtf: "application/rtf",
  xls: "application/vnd.ms-excel",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12",
  xlsb: "application/vnd.ms-excel.sheet.binary.macroEnabled.12",
  ppt: "application/vnd.ms-powerpoint",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  heic: "image/heic",
  heif: "image/heif",
  svg: "image/svg+xml",
  txt: "text/plain",
  csv: "text/csv",
  html: "text/html",
  htm: "text/html",
  json: "application/json",
  xml: "application/xml",
  eml: "message/rfc822",
  msg: "application/vnd.ms-outlook",
  ics: "text/calendar",
  zip: "application/zip",
};

export function guessMimeType(
  filename: string,
  fallback = "application/octet-stream"
): string {
  const ext = getFileExtension(filename);
  return MIME_BY_EXT[ext] || fallback;
}

export function formatReadableDate(date: Date | null, rawFallback?: string): string {
  if (date && !Number.isNaN(date.getTime())) {
    try {
      return date.toLocaleString(undefined, {
        year: "numeric",
        month: "short",
        day: "2-digit",
        hour: "2-digit",
        minute: "2-digit",
      });
    } catch {
      return date.toUTCString();
    }
  }
  return rawFallback || "Unknown date";
}

export function normalizeContentId(cid: string | undefined | null): string {
  if (!cid) return "";
  return cid.trim().replace(/^</, "").replace(/>$/, "").trim().toLowerCase();
}
