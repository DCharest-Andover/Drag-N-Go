/*
 * Drag-N-Go Web Add-in — Local Folder Saver (Option B: Automatic Subfolders)
 *  - Top-level host (Classic Outlook): uses File System Access API directly inside Task Pane.
 *  - Cross-origin iframe host (New Outlook & Outlook on the Web): Chromium blocks
 *    window.showDirectoryPicker() inside cross-origin iframes, so we seamlessly route
 *    folder selection and saving through a top-level Office Dialog (saver-dialog.html)
 *    where window.showDirectoryPicker() and unpartitioned IndexedDB work natively!
 *  - Always creates a sanitized <Email Subject> subfolder (no date prefix, no ZIP files).
 *  - Gracefully falls back to individual downloads if showDirectoryPicker or dialogs are blocked.
 */

/* global window, document, Office */

import type {
  ExtractedFile,
  FileSystemDirectoryHandle,
  ProcessedBatch,
  SaveToFolderResult,
} from "./types";
import { sanitizePathSegment, uint8ArrayToBase64 } from "./utils";

const IDB_NAME = "DragNGoWebDB";
const IDB_VERSION = 1;
const IDB_STORE = "directoryHandles";
const BASE_DIR_KEY = "saveBaseDir";
const LAST_FOLDER_NAME_KEY = "dragNGo.web.lastFolderName.v1";

// Keep Office.js messageChild chunks well below the 1 MB Office Dialog IPC ceiling
const DIALOG_CHUNK_CHARS = 240_000;

export interface SavedFolderStatus {
  supported: boolean;
  viaDialog: boolean;
  handle: FileSystemDirectoryHandle | null;
  folderName: string | null;
  permission: "granted" | "prompt" | "none" | "unsupported";
}

function getCachedFolderName(): string | null {
  try {
    return window.localStorage.getItem(LAST_FOLDER_NAME_KEY) || null;
  } catch {
    return null;
  }
}

export function setCachedFolderName(name: string | null): void {
  try {
    if (name) {
      window.localStorage.setItem(LAST_FOLDER_NAME_KEY, name);
    } else {
      window.localStorage.removeItem(LAST_FOLDER_NAME_KEY);
    }
  } catch {
    // Ignore storage restrictions
  }
}

/**
 * Returns true when running inside a cross-origin iframe (New Outlook & Outlook on the Web),
 * where Chromium blocks window.showDirectoryPicker() with SecurityError.
 */
export function isRunningInCrossOriginIframe(): boolean {
  try {
    if (window.self === window.top) {
      return false;
    }
    // Accessing top.location.origin throws SecurityError when cross-origin
    void window.top?.location.origin;
    return false;
  } catch {
    return true;
  }
}

function canUseOfficeDialog(): boolean {
  return (
    typeof Office !== "undefined" &&
    Boolean(Office.context?.ui) &&
    typeof Office.context.ui.displayDialogAsync === "function"
  );
}

function openHandleDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === "undefined") {
      reject(new Error("IndexedDB is unavailable"));
      return;
    }
    const request = indexedDB.open(IDB_NAME, IDB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () =>
      reject(request.error || new Error("Failed to open IndexedDB"));
  });
}

export async function getSavedDirectoryHandle(): Promise<FileSystemDirectoryHandle | null> {
  try {
    const db = await openHandleDb();
    return await new Promise<FileSystemDirectoryHandle | null>((resolve) => {
      const tx = db.transaction(IDB_STORE, "readonly");
      const req = tx.objectStore(IDB_STORE).get(BASE_DIR_KEY);
      req.onsuccess = () => resolve((req.result as FileSystemDirectoryHandle) || null);
      req.onerror = () => resolve(null);
      tx.oncomplete = () => db.close();
    });
  } catch {
    return null;
  }
}

export async function saveDirectoryHandle(
  handle: FileSystemDirectoryHandle
): Promise<boolean> {
  setCachedFolderName(handle.name);
  try {
    const db = await openHandleDb();
    return await new Promise<boolean>((resolve) => {
      const tx = db.transaction(IDB_STORE, "readwrite");
      const req = tx.objectStore(IDB_STORE).put(handle, BASE_DIR_KEY);
      req.onsuccess = () => resolve(true);
      req.onerror = () => resolve(false);
      tx.oncomplete = () => db.close();
    });
  } catch {
    return false;
  }
}

export function isDirectoryPickerSupported(): boolean {
  return typeof window !== "undefined" && typeof window.showDirectoryPicker === "function";
}

export async function getSavedFolderStatus(): Promise<SavedFolderStatus> {
  const inCrossOriginIframe = isRunningInCrossOriginIframe();

  if (inCrossOriginIframe) {
    if (!isDirectoryPickerSupported() || !canUseOfficeDialog()) {
      return {
        supported: false,
        viaDialog: false,
        handle: null,
        folderName: null,
        permission: "unsupported",
      };
    }

    const cachedName = getCachedFolderName();
    return {
      supported: true,
      viaDialog: true,
      handle: null,
      folderName: cachedName,
      permission: cachedName ? "prompt" : "none",
    };
  }

  if (!isDirectoryPickerSupported()) {
    return {
      supported: false,
      viaDialog: false,
      handle: null,
      folderName: null,
      permission: "unsupported",
    };
  }

  const handle = await getSavedDirectoryHandle();
  if (!handle) {
    return {
      supported: true,
      viaDialog: false,
      handle: null,
      folderName: null,
      permission: "none",
    };
  }

  setCachedFolderName(handle.name);

  try {
    if (typeof handle.queryPermission === "function") {
      const state = await handle.queryPermission({ mode: "readwrite" });
      if (state === "granted") {
        return {
          supported: true,
          viaDialog: false,
          handle,
          folderName: handle.name,
          permission: "granted",
        };
      }
      return {
        supported: true,
        viaDialog: false,
        handle,
        folderName: handle.name,
        permission: "prompt",
      };
    }
    return {
      supported: true,
      viaDialog: false,
      handle,
      folderName: handle.name,
      permission: "granted",
    };
  } catch {
    return {
      supported: true,
      viaDialog: false,
      handle: null,
      folderName: null,
      permission: "none",
    };
  }
}

export function isCrossOriginPickerError(err: unknown): boolean {
  if (!(err instanceof Error)) return false;
  const lower = `${err.name} ${err.message}`.toLowerCase();
  return (
    lower.includes("cross origin") ||
    lower.includes("cross-origin") ||
    lower.includes("sub frame") ||
    lower.includes("subframe")
  );
}

/**
 * Picks a folder directly via window.showDirectoryPicker() (for top-level windows / dialogs).
 */
export async function pickAndRememberFolder(): Promise<FileSystemDirectoryHandle | null> {
  if (!isDirectoryPickerSupported()) {
    return null;
  }

  try {
    const handle = await window.showDirectoryPicker!({
      id: "drag-n-go-web-addin",
      mode: "readwrite",
      startIn: "downloads",
    });
    await saveDirectoryHandle(handle);
    return handle;
  } catch (err: unknown) {
    const errName = err instanceof Error ? err.name : "";
    const errMsg = err instanceof Error ? err.message : String(err);
    if (errName === "AbortError") {
      return null;
    }
    if (isCrossOriginPickerError(err)) {
      throw err;
    }
    const lower = errMsg.toLowerCase();
    if (
      errName === "SecurityError" ||
      lower.includes("system files") ||
      lower.includes("sensitive") ||
      lower.includes("not allowed")
    ) {
      throw new Error(
        "Windows/Edge blocks selecting the root Downloads folder directly — please create or pick a subfolder such as Downloads\\Saved Emails."
      );
    }
    throw new Error(`Could not access that folder: ${errMsg}`);
  }
}

/**
 * Opens the folder picker from Settings, using the top-level Office Dialog automatically
 * when running inside New Outlook / Outlook on the Web's cross-origin iframe.
 */
export async function pickFolderInteractive(): Promise<string | null> {
  if (isRunningInCrossOriginIframe()) {
    if (!canUseOfficeDialog()) {
      throw new Error(
        "Folder selection is unavailable in this Outlook host. Files will download individually to Downloads."
      );
    }
    return openPickFolderDialog();
  }

  try {
    const handle = await pickAndRememberFolder();
    return handle ? handle.name : null;
  } catch (err: unknown) {
    if (isCrossOriginPickerError(err) && canUseOfficeDialog()) {
      return openPickFolderDialog();
    }
    throw err;
  }
}

async function ensureWritePermission(
  handle: FileSystemDirectoryHandle
): Promise<boolean> {
  try {
    if (typeof handle.queryPermission === "function") {
      const current = await handle.queryPermission({ mode: "readwrite" });
      if (current === "granted") return true;
    }
    if (typeof handle.requestPermission === "function") {
      const requested = await handle.requestPermission({ mode: "readwrite" });
      return requested === "granted";
    }
    return true;
  } catch {
    return false;
  }
}

async function resolveUniqueSubfolderName(
  baseDir: FileSystemDirectoryHandle,
  desiredName: string
): Promise<string> {
  const safeDesired = sanitizePathSegment(desiredName, "Email Export", 80);

  const exists = async (candidate: string): Promise<boolean> => {
    try {
      await baseDir.getDirectoryHandle(candidate, { create: false });
      return true;
    } catch (err: unknown) {
      const name = err instanceof Error ? err.name : "";
      if (name === "NotFoundError") {
        return false;
      }
      return true;
    }
  };

  if (!(await exists(safeDesired))) {
    return safeDesired;
  }

  for (let i = 2; i <= 99; i += 1) {
    const candidate = `${safeDesired} (${i})`;
    if (!(await exists(candidate))) {
      return candidate;
    }
  }

  return `${safeDesired} (${Date.now()})`;
}

export function downloadSingleFile(item: ExtractedFile): void {
  const url = URL.createObjectURL(item.blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = item.name;
  link.style.display = "none";
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  window.setTimeout(() => URL.revokeObjectURL(url), 10000);
}

async function triggerFallbackIndividualDownloads(items: ExtractedFile[]): Promise<void> {
  for (let i = 0; i < items.length; i += 1) {
    downloadSingleFile(items[i]);
    if (i < items.length - 1) {
      await new Promise<void>((resolve) => window.setTimeout(resolve, 180));
    }
  }
}

export function isOpenFilePickerSupported(): boolean {
  return (
    typeof window !== "undefined" &&
    typeof window.showOpenFilePicker === "function"
  );
}

/**
 * Opens Windows' native Open File dialog pre-navigated directly inside the saved
 * <Email Subject> subfolder so the user can select files (Ctrl+A) and drag them
 * straight into a browser upload area, then press Cancel / Esc.
 */
export async function openSavedFolderFilePicker(
  subDirHandle: FileSystemDirectoryHandle
): Promise<void> {
  if (!isOpenFilePickerSupported()) {
    throw new Error("File picker is not supported in this browser.");
  }
  try {
    await window.showOpenFilePicker!({
      id: "drag-n-go-saved-files",
      multiple: true,
      startIn: subDirHandle,
    });
  } catch (err: unknown) {
    const errName = err instanceof Error ? err.name : "";
    // Pressing Cancel / Esc is the normal way to dismiss the picker after dragging files out
    if (errName === "AbortError") {
      return;
    }
    throw err;
  }
}

export async function writeItemsToDirectoryHandle(
  baseHandle: FileSystemDirectoryHandle,
  folderName: string,
  items: ExtractedFile[]
): Promise<SaveToFolderResult> {
  const subfolderName = await resolveUniqueSubfolderName(baseHandle, folderName);
  const subDirHandle = await baseHandle.getDirectoryHandle(subfolderName, {
    create: true,
  });

  let savedCount = 0;
  for (const item of items) {
    const fileHandle = await subDirHandle.getFileHandle(item.name, { create: true });
    const writable = await fileHandle.createWritable();
    await writable.write(item.blob);
    await writable.close();
    savedCount += 1;
  }

  setCachedFolderName(baseHandle.name);

  return {
    mode: "folder",
    baseFolderName: baseHandle.name,
    subfolderName,
    subDirHandle,
    savedCount,
  };
}

function buildDialogUrl(mode: "pick-folder" | "save-batch"): string {
  const base = new URL("./saver-dialog.html", window.location.href);
  base.searchParams.set("mode", mode);
  return base.toString();
}

function displayDialogDirect(
  url: string,
  height: number,
  width: number,
  callback: (asyncResult: Office.AsyncResult<Office.Dialog>) => void
): void {
  // Use promptBeforeOpen: false so Outlook does not show "Drag-N-Go wants to display a new window [Allow]"
  // on every click. If a strict popup blocker rejects it (12005 / 12009), fall back to promptBeforeOpen: true.
  Office.context.ui.displayDialogAsync(
    url,
    { height, width, displayInIframe: false, promptBeforeOpen: false },
    (firstResult) => {
      if (firstResult.status === Office.AsyncResultStatus.Succeeded) {
        callback(firstResult);
        return;
      }
      const code = firstResult.error?.code;
      if (code === 12005 || code === 12009 || code === 12004) {
        Office.context.ui.displayDialogAsync(
          url,
          { height, width, displayInIframe: false, promptBeforeOpen: true },
          callback
        );
        return;
      }
      callback(firstResult);
    }
  );
}

function openPickFolderDialog(): Promise<string | null> {
  return new Promise((resolve, reject) => {
    const url = buildDialogUrl("pick-folder");
    displayDialogDirect(url, 42, 34, (asyncResult) => {
      if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
        reject(
          new Error(
            asyncResult.error?.message ||
              "Could not open the folder picker window. Please allow popups for Outlook."
          )
        );
        return;
      }

      const dialog = asyncResult.value;
      let settled = false;
      const finish = (folderName: string | null): void => {
        if (settled) return;
        settled = true;
        window.setTimeout(() => {
          try {
            dialog.close();
          } catch {
            // Ignore close errors
          }
        }, 150);
        resolve(folderName);
      };

      dialog.addEventHandler(
        Office.EventType.DialogMessageReceived,
        (arg: { message: string } | { error: number }) => {
          if (!("message" in arg)) return;
          try {
            const payload = JSON.parse(arg.message) as {
              type?: string;
              folderName?: string;
            };
            if (payload.type === "folder-picked" && payload.folderName) {
              setCachedFolderName(payload.folderName);
              finish(payload.folderName);
            } else {
              finish(null);
            }
          } catch {
            finish(null);
          }
        }
      );

      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        finish(null);
      });
    });
  });
}

async function streamBatchToDialog(
  dialog: Office.Dialog,
  batch: ProcessedBatch
): Promise<void> {
  const send = (obj: Record<string, unknown>): void => {
    dialog.messageChild(JSON.stringify(obj));
  };

  send({
    type: "batch-start",
    folderName: batch.folderName,
    totalFiles: batch.allItems.length,
  });

  for (let i = 0; i < batch.allItems.length; i += 1) {
    const item = batch.allItems[i];
    const buffer = await item.blob.arrayBuffer();
    const fullB64 = uint8ArrayToBase64(new Uint8Array(buffer));
    const totalChunks = Math.max(1, Math.ceil(fullB64.length / DIALOG_CHUNK_CHARS));

    for (let c = 0; c < totalChunks; c += 1) {
      const start = c * DIALOG_CHUNK_CHARS;
      const slice = fullB64.slice(start, start + DIALOG_CHUNK_CHARS);
      send({
        type: "file-chunk",
        fileIndex: i,
        name: item.name,
        mimeType: item.mimeType || "application/octet-stream",
        chunkIndex: c,
        totalChunks,
        data: slice,
      });
    }
  }

  send({ type: "batch-end" });
}

function openSaveBatchDialog(batch: ProcessedBatch): Promise<SaveToFolderResult> {
  return new Promise((resolve, reject) => {
    const url = buildDialogUrl("save-batch");
    displayDialogDirect(url, 46, 36, (asyncResult) => {
      if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
        reject(
          new Error(
            asyncResult.error?.message ||
              "Could not open the Save dialog window. Please allow popups for Outlook."
          )
        );
        return;
      }

      const dialog = asyncResult.value;
      let settled = false;
      let transferStarted = false;
      let lastSavedResult: SaveToFolderResult | null = null;

      const finish = (result: SaveToFolderResult): void => {
        if (settled) return;
        settled = true;
        window.setTimeout(() => {
          try {
            dialog.close();
          } catch {
            // Ignore close errors
          }
        }, 150);
        resolve(result);
      };

      dialog.addEventHandler(
        Office.EventType.DialogMessageReceived,
        (arg: { message: string } | { error: number }) => {
          if (!("message" in arg)) return;
          try {
            const payload = JSON.parse(arg.message) as {
              type?: string;
              mode?: "folder" | "fallback";
              baseFolderName?: string;
              subfolderName?: string;
              savedCount?: number;
              note?: string;
            };

            if (payload.type === "dialog-ready" && !transferStarted) {
              transferStarted = true;
              void streamBatchToDialog(dialog, batch).catch((streamErr) => {
                if (!settled) {
                  settled = true;
                  window.setTimeout(() => {
                    try {
                      dialog.close();
                    } catch {
                      // Ignore
                    }
                  }, 150);
                  reject(
                    streamErr instanceof Error
                      ? streamErr
                      : new Error("Failed to send files to Save dialog.")
                  );
                }
              });
              return;
            }

            // Dialog saved the files and is staying open so the user can click "Open Saved Folder"
            if (payload.type === "saved-open") {
              if (payload.baseFolderName) {
                setCachedFolderName(payload.baseFolderName);
              }
              lastSavedResult = {
                mode: payload.mode || "folder",
                baseFolderName: payload.baseFolderName,
                subfolderName: payload.subfolderName,
                savedCount: payload.savedCount || batch.allItems.length,
                note: payload.note,
              };
              return;
            }

            if (payload.type === "saved") {
              if (payload.baseFolderName) {
                setCachedFolderName(payload.baseFolderName);
              }
              finish({
                mode: payload.mode || "folder",
                baseFolderName: payload.baseFolderName,
                subfolderName: payload.subfolderName,
                savedCount: payload.savedCount || batch.allItems.length,
                note: payload.note,
              });
              return;
            }

            if (payload.type === "done") {
              finish(lastSavedResult || { mode: "cancelled", savedCount: 0 });
              return;
            }

            if (payload.type === "cancelled") {
              finish(lastSavedResult || { mode: "cancelled", savedCount: 0 });
            }
          } catch {
            finish(lastSavedResult || { mode: "cancelled", savedCount: 0 });
          }
        }
      );

      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        finish(lastSavedResult || { mode: "cancelled", savedCount: 0 });
      });
    });
  });
}

export async function tryAutoSaveBatch(
  batch: ProcessedBatch
): Promise<SaveToFolderResult | null> {
  if (batch.allItems.length === 0) return null;

  const status = await getSavedFolderStatus();
  if (!status.supported) {
    await triggerFallbackIndividualDownloads(batch.allItems);
    return {
      mode: "fallback",
      savedCount: batch.allItems.length,
      note:
        "This Outlook host does not support direct subfolder creation — downloaded each file to your browser's Downloads folder instead.",
    };
  }

  // In cross-origin iframes (New Outlook / Outlook on the Web), wait for the user's Save click
  // so displayDialogAsync opens cleanly without popup blockers.
  if (status.viaDialog) {
    return null;
  }

  if (status.permission === "granted" && status.handle) {
    return writeItemsToDirectoryHandle(status.handle, batch.folderName, batch.allItems);
  }

  return null;
}

export async function saveBatchToFolder(
  batch: ProcessedBatch
): Promise<SaveToFolderResult> {
  if (batch.allItems.length === 0) {
    return { mode: "cancelled", savedCount: 0 };
  }

  // Cross-origin iframe (New Outlook & Outlook on the Web) -> use top-level Office Dialog!
  if (isRunningInCrossOriginIframe()) {
    if (isDirectoryPickerSupported() && canUseOfficeDialog()) {
      try {
        return await openSaveBatchDialog(batch);
      } catch {
        // If popups/dialogs are blocked, fall back gracefully to individual downloads
        await triggerFallbackIndividualDownloads(batch.allItems);
        return {
          mode: "fallback",
          savedCount: batch.allItems.length,
          note:
            "Could not open the folder save dialog (popups may be blocked) — downloaded each file to Downloads instead.",
        };
      }
    }

    await triggerFallbackIndividualDownloads(batch.allItems);
    return {
      mode: "fallback",
      savedCount: batch.allItems.length,
      note:
        "This Outlook host does not support direct subfolder creation — downloaded each file to Downloads instead.",
    };
  }

  if (!isDirectoryPickerSupported()) {
    await triggerFallbackIndividualDownloads(batch.allItems);
    return {
      mode: "fallback",
      savedCount: batch.allItems.length,
      note:
        "This Outlook host does not support direct subfolder creation — downloaded each file to Downloads instead.",
    };
  }

  let baseHandle = await getSavedDirectoryHandle();
  if (baseHandle) {
    const permitted = await ensureWritePermission(baseHandle);
    if (!permitted) {
      baseHandle = null;
    }
  }

  if (!baseHandle) {
    try {
      baseHandle = await pickAndRememberFolder();
    } catch (err: unknown) {
      if (isCrossOriginPickerError(err) && canUseOfficeDialog()) {
        return openSaveBatchDialog(batch);
      }
      throw err;
    }
    if (!baseHandle) {
      return { mode: "cancelled", savedCount: 0 };
    }
  }

  return writeItemsToDirectoryHandle(baseHandle, batch.folderName, batch.allItems);
}
