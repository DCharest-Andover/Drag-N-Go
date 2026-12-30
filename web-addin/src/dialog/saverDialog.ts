/*
 * Top-level Office Dialog page for saving files via the File System Access API
 * when the main Task Pane runs inside a cross-origin iframe (New Outlook & Outlook on the Web).
 *
 * Because this dialog runs as a top-level window on our own origin, Chromium allows
 * window.showDirectoryPicker() AND unpartitioned IndexedDB persistence of the folder handle!
 */

/* global document, window, Office */

import {
  downloadSingleFile,
  getSavedDirectoryHandle,
  getSavedFolderStatus,
  isDirectoryPickerSupported,
  isOpenFilePickerSupported,
  openSavedFolderFilePicker,
  pickAndRememberFolder,
  writeItemsToDirectoryHandle,
} from "../taskpane/storageAndSaver";
import type { ExtractedFile, FileSystemDirectoryHandle } from "../taskpane/types";
import { generateItemId } from "../taskpane/utils";

interface IncomingFileAccumulator {
  name: string;
  mimeType: string;
  totalChunks: number;
  chunks: string[];
  receivedCount: number;
}

type ParentToDialogMessage =
  | {
      type: "batch-start";
      folderName: string;
      totalFiles: number;
    }
  | {
      type: "file-chunk";
      fileIndex: number;
      name: string;
      mimeType: string;
      chunkIndex: number;
      totalChunks: number;
      data: string;
    }
  | {
      type: "batch-end";
    };

const urlParams = new URLSearchParams(window.location.search);
const mode: "pick-folder" | "save-batch" =
  urlParams.get("mode") === "pick-folder" ? "pick-folder" : "save-batch";

let targetFolderName = "Email Export";
let expectedFiles = 0;
const fileAccumulators = new Map<number, IncomingFileAccumulator>();
let receivedItems: ExtractedFile[] = [];
let rememberedHandle: FileSystemDirectoryHandle | null = null;
let savedSubDirHandle: FileSystemDirectoryHandle | null = null;
let isWorking = false;

function getEl<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) throw new Error(`Missing #${id}`);
  return el as T;
}

function sendToParent(payload: Record<string, unknown>): void {
  try {
    if (
      typeof Office !== "undefined" &&
      Office.context?.ui &&
      typeof Office.context.ui.messageParent === "function"
    ) {
      Office.context.ui.messageParent(JSON.stringify(payload));
    }
  } catch {
    // Ignore if parent closed
  }
}

function showLoading(text: string): void {
  getEl<HTMLDivElement>("dlg-loading").hidden = false;
  getEl<HTMLDivElement>("dlg-loading-text").textContent = text;
  getEl<HTMLElement>("dlg-ready").hidden = true;
}

function showError(msg: string): void {
  const el = getEl<HTMLDivElement>("dlg-error");
  el.textContent = msg;
  el.hidden = false;
}

function clearMessages(): void {
  getEl<HTMLDivElement>("dlg-error").hidden = true;
  getEl<HTMLDivElement>("dlg-success").hidden = true;
}

function showSuccess(msg: string): void {
  const el = getEl<HTMLDivElement>("dlg-success");
  el.textContent = msg;
  el.hidden = false;
}

function base64ToBlob(base64: string, mimeType: string): Blob {
  const binary = atob(base64);
  const len = binary.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i += 1) {
    bytes[i] = binary.charCodeAt(i);
  }
  return new Blob([bytes], { type: mimeType || "application/octet-stream" });
}

async function ensureWritePermission(
  handle: FileSystemDirectoryHandle
): Promise<{ granted: boolean; wasPrompted: boolean }> {
  try {
    if (typeof handle.queryPermission === "function") {
      const current = await handle.queryPermission({ mode: "readwrite" });
      if (current === "granted") {
        return { granted: true, wasPrompted: false };
      }
    }
    if (typeof handle.requestPermission === "function") {
      const requested = await handle.requestPermission({ mode: "readwrite" });
      return { granted: requested === "granted", wasPrompted: true };
    }
    return { granted: true, wasPrompted: false };
  } catch {
    return { granted: false, wasPrompted: false };
  }
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => window.setTimeout(resolve, ms));
}

async function writeAndFinish(
  handle: FileSystemDirectoryHandle,
  waitBeforeWriteMs = 0
): Promise<void> {
  showLoading(`Saving ${receivedItems.length} file(s) to ${handle.name}\\${targetFolderName}...`);

  // Give WebView2's native permission bubble time to finish dismissing & committing
  // "Allow on every visit" before starting file writes.
  if (waitBeforeWriteMs > 0) {
    await delay(waitBeforeWriteMs);
  }

  const result = await writeItemsToDirectoryHandle(
    handle,
    targetFolderName,
    receivedItems
  );
  savedSubDirHandle = result.subDirHandle || null;

  showSuccess(
    `Saved ${result.savedCount} file(s) to ${result.baseFolderName}\\${result.subfolderName}`
  );
  getEl<HTMLDivElement>("dlg-loading").hidden = true;
  getEl<HTMLElement>("dlg-ready").hidden = true;
  getEl<HTMLDivElement>("dialog-subtitle").textContent = "Files saved";

  // Auto-close cleanly after briefly showing confirmation (no awkward modal file picker)
  await delay(550);
  sendToParent({
    type: "saved",
    mode: "folder",
    baseFolderName: result.baseFolderName,
    subfolderName: result.subfolderName,
    savedCount: result.savedCount,
  });
}

async function handleOpenPickerClick(): Promise<void> {
  if (!savedSubDirHandle) return;
  clearMessages();
  try {
    await openSavedFolderFilePicker(savedSubDirHandle);
  } catch (err: unknown) {
    showError(
      err instanceof Error ? err.message : "Could not open the folder picker."
    );
  }
}

async function fallbackDownloadAndFinish(): Promise<void> {
  showLoading(`Downloading ${receivedItems.length} file(s)...`);
  for (let i = 0; i < receivedItems.length; i += 1) {
    downloadSingleFile(receivedItems[i]);
    if (i < receivedItems.length - 1) {
      await new Promise<void>((resolve) => window.setTimeout(resolve, 180));
    }
  }
  sendToParent({
    type: "saved",
    mode: "fallback",
    savedCount: receivedItems.length,
    note: "This browser does not support folder selection directly — downloaded each file to Downloads instead.",
  });
}

async function showReadyUi(): Promise<void> {
  const status = await getSavedFolderStatus();
  rememberedHandle = status.handle;

  const subtitle = getEl<HTMLDivElement>("dialog-subtitle");
  const summary = getEl<HTMLDivElement>("dlg-summary");
  const folderPreview = getEl<HTMLDivElement>("dlg-folder-preview");
  const fileCount = getEl<HTMLDivElement>("dlg-file-count");
  const primaryBtn = getEl<HTMLButtonElement>("dlg-btn-primary");
  const changeBtn = getEl<HTMLButtonElement>("dlg-btn-change");
  const tip = getEl<HTMLDivElement>("dlg-tip");

  if (mode === "pick-folder") {
    subtitle.textContent = "Choose default save folder";
    summary.hidden = true;
    primaryBtn.textContent = status.folderName
      ? `Choose New Folder (Current: ${status.folderName})`
      : "Choose Save Folder...";
    changeBtn.hidden = true;
    tip.hidden = false;
    getEl<HTMLDivElement>("dlg-loading").hidden = true;
    getEl<HTMLElement>("dlg-ready").hidden = false;
    return;
  }

  // Save-batch mode
  if (!isDirectoryPickerSupported()) {
    await fallbackDownloadAndFinish();
    return;
  }

  // If permission is ALREADY granted on the remembered folder, save immediately without another click!
  if (status.permission === "granted" && status.handle) {
    try {
      await writeAndFinish(status.handle);
      return;
    } catch {
      // Fall through to interactive prompt if handle went stale
    }
  }

  subtitle.textContent = "Save email PDF & attachments";
  summary.hidden = false;
  folderPreview.textContent = status.folderName
    ? `${status.folderName}\\${targetFolderName}`
    : `<Selected Folder>\\${targetFolderName}`;
  fileCount.textContent = `${receivedItems.length} ${
    receivedItems.length === 1 ? "file" : "files"
  } ready to save`;

  if (status.folderName) {
    primaryBtn.textContent = `Save to ${status.folderName}`;
    changeBtn.hidden = false;
    tip.hidden = true;
  } else {
    primaryBtn.textContent = "Choose Save Folder & Save";
    changeBtn.hidden = true;
    tip.hidden = false;
  }

  getEl<HTMLDivElement>("dlg-loading").hidden = true;
  getEl<HTMLElement>("dlg-ready").hidden = false;
}

async function handlePrimaryClick(forcePickNew: boolean): Promise<void> {
  if (isWorking) return;
  isWorking = true;
  clearMessages();

  try {
    if (!isDirectoryPickerSupported()) {
      if (mode === "pick-folder") {
        showError("This browser does not support folder selection.");
        return;
      }
      await fallbackDownloadAndFinish();
      return;
    }

    if (mode === "pick-folder") {
      const picked = await pickAndRememberFolder();
      if (!picked) {
        return;
      }
      sendToParent({
        type: "folder-picked",
        folderName: picked.name,
      });
      return;
    }

    // Save-batch mode
    let handle: FileSystemDirectoryHandle | null = forcePickNew
      ? null
      : rememberedHandle || (await getSavedDirectoryHandle());
    let waitBeforeWriteMs = 0;

    if (handle) {
      const perm = await ensureWritePermission(handle);
      if (!perm.granted) {
        handle = null;
      } else if (perm.wasPrompted) {
        waitBeforeWriteMs = 450;
      }
    }

    if (!handle) {
      handle = await pickAndRememberFolder();
      if (!handle) {
        return;
      }
      rememberedHandle = handle;
      waitBeforeWriteMs = 450;
    }

    await writeAndFinish(handle, waitBeforeWriteMs);
  } catch (err: unknown) {
    const msg =
      err instanceof Error ? err.message : "Could not save files to that folder.";
    getEl<HTMLDivElement>("dlg-loading").hidden = true;
    getEl<HTMLElement>("dlg-ready").hidden = false;
    showError(msg);
  } finally {
    isWorking = false;
  }
}

function handleParentMessage(rawMessage: string): void {
  try {
    const msg = JSON.parse(rawMessage) as ParentToDialogMessage;

    if (msg.type === "batch-start") {
      targetFolderName = msg.folderName || "Email Export";
      expectedFiles = msg.totalFiles || 0;
      fileAccumulators.clear();
      receivedItems = [];
      showLoading(`Transferring ${expectedFiles} file(s)...`);
      return;
    }

    if (msg.type === "file-chunk") {
      let acc = fileAccumulators.get(msg.fileIndex);
      if (!acc) {
        acc = {
          name: msg.name,
          mimeType: msg.mimeType,
          totalChunks: msg.totalChunks,
          chunks: new Array<string>(msg.totalChunks),
          receivedCount: 0,
        };
        fileAccumulators.set(msg.fileIndex, acc);
      }
      if (acc.chunks[msg.chunkIndex] === undefined) {
        acc.chunks[msg.chunkIndex] = msg.data;
        acc.receivedCount += 1;
      }
      return;
    }

    if (msg.type === "batch-end") {
      const indices = Array.from(fileAccumulators.keys()).sort((a, b) => a - b);
      receivedItems = [];
      for (const idx of indices) {
        const acc = fileAccumulators.get(idx);
        if (!acc) continue;
        const fullBase64 = acc.chunks.join("");
        const blob = base64ToBlob(fullBase64, acc.mimeType);
        receivedItems.push({
          id: generateItemId("dlg"),
          name: acc.name,
          mimeType: acc.mimeType,
          size: blob.size,
          blob,
          kind: acc.mimeType === "application/pdf" ? "pdf" : "attachment",
        });
      }
      void showReadyUi();
    }
  } catch (err: unknown) {
    showError(
      err instanceof Error ? err.message : "Failed to receive files from Outlook."
    );
  }
}

function initDialog(): void {
  getEl<HTMLButtonElement>("dlg-btn-primary").addEventListener(
    "click",
    () => void handlePrimaryClick(false)
  );
  getEl<HTMLButtonElement>("dlg-btn-change").addEventListener(
    "click",
    () => void handlePrimaryClick(true)
  );
  getEl<HTMLButtonElement>("dlg-btn-open-picker").addEventListener(
    "click",
    () => void handleOpenPickerClick()
  );
  getEl<HTMLButtonElement>("dlg-btn-cancel").addEventListener("click", () => {
    sendToParent({ type: savedSubDirHandle ? "done" : "cancelled" });
  });

  if (
    typeof Office !== "undefined" &&
    Office.context?.ui &&
    typeof Office.context.ui.addHandlerAsync === "function" &&
    Office.EventType?.DialogParentMessageReceived
  ) {
    Office.context.ui.addHandlerAsync(
      Office.EventType.DialogParentMessageReceived,
      (arg: { message: string }) => {
        handleParentMessage(arg.message);
      }
    );
  }

  if (mode === "pick-folder") {
    void showReadyUi();
  } else {
    showLoading("Loading files from Outlook...");
    sendToParent({ type: "dialog-ready" });
  }
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(() => {
    initDialog();
  });
} else {
  document.addEventListener("DOMContentLoaded", initDialog);
}
