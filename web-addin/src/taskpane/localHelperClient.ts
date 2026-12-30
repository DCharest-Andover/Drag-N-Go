/*
 * Client for the optional local Windows Companion Helper (DragNGoHelper.exe)
 * listening strictly on loopback 127.0.0.1:47291.
 *
 * When installed and running on Windows, Drag-N-Go automatically hands converted
 * PDF + extracted attachments to the local helper (%TEMP%\Drag-N-Go, 30-min cleanup)
 * and pops up the native Windows Floating Drag Pill (CF_HDROP) — zero folder pickers,
 * zero Edge permission prompts, and zero cloud transfer!
 */

import type { ConversionOptions, ExtractedFile, ProcessedBatch } from "./types";
import { uint8ArrayToBase64 } from "./utils";

const HELPER_BASE_URL = "http://127.0.0.1:47291";
const HELPER_HEADERS: Record<string, string> = {
  "X-DragNGo-Client": "1",
};

export interface LocalHelperStatus {
  available: boolean;
  version?: string;
  cleanupMinutes?: number;
  convertEmail?: boolean;
  convertWord?: boolean;
  convertExcel?: boolean;
  convertImages?: boolean;
}

export interface StageToHelperResult {
  ok: boolean;
  fileCount: number;
  folderName: string;
}

export interface HelperHtmlDoc {
  name: string;
  html: string;
}

/**
 * Sends prepared standalone email HTML docs + raw attachments + conversion flags directly
 * to Drag-N-Go Local Helper so Windows renders crisp native Edge/Word/Excel/WIC PDFs
 * and pops the Floating Drag Pill in the bottom-right corner above the clock!
 */
export async function stageNativeEmailToLocalHelper(
  subject: string,
  htmlDocs: HelperHtmlDoc[],
  rawAttachments: ExtractedFile[],
  options: ConversionOptions
): Promise<StageToHelperResult> {
  const attachments: Array<{ name: string; base64: string }> = [];
  for (const att of rawAttachments) {
    const buf = await att.blob.arrayBuffer();
    attachments.push({
      name: att.name,
      base64: uint8ArrayToBase64(new Uint8Array(buf)),
    });
  }

  const resp = await fetch(`${HELPER_BASE_URL}/stage-email`, {
    method: "POST",
    mode: "cors",
    headers: {
      ...HELPER_HEADERS,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      subject: subject || "Email Export",
      htmlDocs,
      attachments,
      options: {
        convertWord: options.convertAttachedWordToPdf,
        convertExcel: options.convertAttachedExcelToPdf,
        convertImages: options.convertAttachedImagesToPdf,
      },
    }),
  });

  if (!resp.ok) {
    throw new Error(`Local Helper returned HTTP ${resp.status}`);
  }

  const data = (await resp.json()) as {
    ok?: boolean;
    fileCount?: number;
    folderName?: string;
    error?: string;
  };

  if (!data.ok) {
    throw new Error(data.error || "Local Helper failed to process email.");
  }

  return {
    ok: true,
    fileCount: data.fileCount || htmlDocs.length + attachments.length,
    folderName: data.folderName || subject,
  };
}

export async function checkLocalHelperAvailable(
  timeoutMs = 700
): Promise<LocalHelperStatus> {
  const controller =
    typeof AbortController !== "undefined" ? new AbortController() : null;
  const timer = window.setTimeout(() => {
    try {
      controller?.abort();
    } catch {
      // Ignore
    }
  }, timeoutMs);

  try {
    const resp = await fetch(`${HELPER_BASE_URL}/health`, {
      method: "GET",
      mode: "cors",
      cache: "no-store",
      signal: controller ? controller.signal : undefined,
    });
    if (!resp.ok) {
      return { available: false };
    }
    const data = (await resp.json()) as {
      ok?: boolean;
      version?: string;
      cleanupMinutes?: number;
      convertEmail?: boolean;
      convertWord?: boolean;
      convertExcel?: boolean;
      convertImages?: boolean;
    };
    if (data && data.ok) {
      return {
        available: true,
        version: data.version || "1.0",
        cleanupMinutes: data.cleanupMinutes || 30,
        convertEmail:
          typeof data.convertEmail === "boolean" ? data.convertEmail : true,
        convertWord:
          typeof data.convertWord === "boolean" ? data.convertWord : false,
        convertExcel:
          typeof data.convertExcel === "boolean" ? data.convertExcel : false,
        convertImages:
          typeof data.convertImages === "boolean" ? data.convertImages : false,
      };
    }
    return { available: false };
  } catch {
    return { available: false };
  } finally {
    window.clearTimeout(timer);
  }
}

export async function stageBatchToLocalHelper(
  batch: ProcessedBatch
): Promise<StageToHelperResult> {
  const files: Array<{ name: string; base64: string }> = [];

  for (const item of batch.allItems) {
    const buf = await item.blob.arrayBuffer();
    files.push({
      name: item.name,
      base64: uint8ArrayToBase64(new Uint8Array(buf)),
    });
  }

  const resp = await fetch(`${HELPER_BASE_URL}/stage`, {
    method: "POST",
    mode: "cors",
    headers: {
      ...HELPER_HEADERS,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      subject: batch.folderName || batch.subject || "Email Export",
      files,
    }),
  });

  if (!resp.ok) {
    throw new Error(`Local Helper returned HTTP ${resp.status}`);
  }

  const data = (await resp.json()) as {
    ok?: boolean;
    fileCount?: number;
    folderName?: string;
    error?: string;
  };

  if (!data.ok) {
    throw new Error(data.error || "Local Helper failed to stage files.");
  }

  return {
    ok: true,
    fileCount: data.fileCount || batch.allItems.length,
    folderName: data.folderName || batch.folderName,
  };
}

export async function reopenLocalDragPill(): Promise<void> {
  await fetch(`${HELPER_BASE_URL}/reopen`, {
    method: "POST",
    mode: "cors",
    headers: HELPER_HEADERS,
  });
}

export async function openLocalHelperFolder(): Promise<void> {
  await fetch(`${HELPER_BASE_URL}/open-folder`, {
    method: "POST",
    mode: "cors",
    headers: HELPER_HEADERS,
  });
}

export async function hideLocalDragPill(): Promise<void> {
  try {
    await fetch(`${HELPER_BASE_URL}/hide`, {
      method: "POST",
      mode: "cors",
      headers: HELPER_HEADERS,
    });
  } catch {
    // Ignore if helper is not running
  }
}
