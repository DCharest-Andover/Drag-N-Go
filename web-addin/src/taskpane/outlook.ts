/*
 * Drag-N-Go Web Add-in — Task Pane Controller
 *
 * Dual-mode seamless UX:
 *  1. When Drag-N-Go Local Windows Helper is running on 127.0.0.1:47291:
 *     Automatically converts the selected email & attachments and pops up the
 *     native Windows Floating Drag Pill (CF_HDROP) — zero folder pickers, zero
 *     permission popups, 30-min %TEMP%\Drag-N-Go auto-cleanup!
 *  2. When Local Helper is not installed (Mac / unmanaged browser):
 *     Automatically falls back to local browser folder saving (<Email Subject> subfolders).
 */

/* global document, window, Office */

import { processAttachmentsWithOptions } from "./attachmentConverter";
import {
  checkLocalHelperAvailable,
  hideLocalDragPill,
  openLocalHelperFolder,
  reopenLocalDragPill,
  stageBatchToLocalHelper,
  type LocalHelperStatus,
} from "./localHelperClient";
import { readSelectedOutlookEmail } from "./outlookItemReader";
import { generateEmailPdf } from "./pdfGenerator";
import { loadConversionOptions, saveConversionOptions } from "./settings";
import {
  getSavedFolderStatus,
  pickFolderInteractive,
  saveBatchToFolder,
  tryAutoSaveBatch,
} from "./storageAndSaver";
import type {
  ConversionOptions,
  ExtractedFile,
  ParsedEmail,
  ProcessedBatch,
  SaveToFolderResult,
} from "./types";
import { buildEmailBaseName, formatFileSize, generateItemId } from "./utils";
import { CHANGELOG_ENTRIES, VERSION_INFO } from "./versionInfo";

type BannerKind = "info" | "success" | "error";
type SettingsTabId = "settings" | "about" | "changelog";

const isDialogFallbackMode =
  typeof window !== "undefined" &&
  new URLSearchParams(window.location.search).get("mode") === "dialog";

let currentBatch: ProcessedBatch | null = null;
let dialogParsedEmail: ParsedEmail | null = null;
let localHelperStatus: LocalHelperStatus = { available: false };
let conversionOptions: ConversionOptions = loadConversionOptions();
let optionsDirtyWhileSettingsOpen = false;
let isBusy = false;
let extractionSeq = 0;

function getEl<T extends HTMLElement>(id: string): T {
  const el = document.getElementById(id);
  if (!el) {
    throw new Error(`Missing required DOM element: #${id}`);
  }
  return el as T;
}

function showBanner(kind: BannerKind, message: string): void {
  const banner = getEl<HTMLDivElement>("banner");
  const text = getEl<HTMLDivElement>("banner-text");
  banner.className = `banner banner--${kind}`;
  text.textContent = message;
  banner.hidden = false;
}

function hideBanner(): void {
  getEl<HTMLDivElement>("banner").hidden = true;
}

function setLoadingState(loading: boolean, message?: string): void {
  isBusy = loading;
  const loadingCard = getEl<HTMLElement>("loading-card");
  const loadingText = getEl<HTMLDivElement>("loading-text");
  const refreshBtn = getEl<HTMLButtonElement>("btn-refresh");

  loadingCard.hidden = !loading;
  refreshBtn.disabled = loading;

  if (message) {
    loadingText.textContent = message;
  }
}

function updateHelperSettingsBadge(): void {
  const el = getEl<HTMLDivElement>("settings-helper-status");
  if (localHelperStatus.available) {
    el.className = "helper-status helper-status--on";
    el.textContent = `Connected (v${localHelperStatus.version || "1.0"}) — Drag Window active with ${
      localHelperStatus.cleanupMinutes || 30
    }-min %TEMP% auto-cleanup.`;
  } else {
    el.className = "helper-status helper-status--off";
    el.textContent =
      "Not detected — using browser folder saving below. Install Drag-N-Go Local Helper on Windows for 1-click Drag Window support.";
  }
}

async function refreshFolderUi(alreadySaved = false): Promise<void> {
  const settingsName = getEl<HTMLSpanElement>("settings-folder-name");
  const saveBtn = getEl<HTMLButtonElement>("btn-save-folder");
  const saveLabel = getEl<HTMLSpanElement>("btn-save-folder-label");
  const firstRunTip = getEl<HTMLDivElement>("first-run-tip");
  const helperActions = getEl<HTMLDivElement>("helper-actions");

  updateHelperSettingsBadge();

  const status = await getSavedFolderStatus();
  if (!status.supported) {
    settingsName.textContent = "Browser default Downloads";
  } else if (status.folderName) {
    settingsName.textContent = status.folderName;
  } else {
    settingsName.textContent = "Not set";
  }

  // When Local Windows Helper is active, show the sleek Pill actions instead of browser folder prompts
  if (localHelperStatus.available) {
    helperActions.hidden = false;
    saveBtn.hidden = true;
    firstRunTip.hidden = true;
    return;
  }

  helperActions.hidden = true;

  if (!status.supported) {
    saveLabel.textContent = alreadySaved ? "Download Files Again" : "Download Files";
    saveBtn.hidden = alreadySaved;
    firstRunTip.hidden = true;
    return;
  }

  if (status.folderName) {
    saveLabel.textContent = alreadySaved
      ? `Save Again to ${status.folderName}`
      : `Save to ${status.folderName}`;
    saveBtn.hidden = alreadySaved;
    firstRunTip.hidden = true;
  } else {
    saveLabel.textContent = "Choose Save Folder & Save";
    saveBtn.hidden = false;
    firstRunTip.hidden = false;
  }
}

function getFileExtensionLabel(name: string, kind: ExtractedFile["kind"]): string {
  if (kind === "pdf") return "PDF";
  const ext = name.split(".").pop()?.trim().toUpperCase() || "";
  if (ext && ext.length <= 4 && ext !== name.toUpperCase()) {
    return ext;
  }
  return "FILE";
}

function showSaveOutcome(result: SaveToFolderResult, fallbackNotes: string[]): void {
  const extraNote =
    fallbackNotes.length > 0 ? ` (${fallbackNotes.length} file kept in original format.)` : "";

  if (result.mode === "folder") {
    showBanner(
      "success",
      `Saved ${result.savedCount} file(s) to ${result.baseFolderName}\\${result.subfolderName}${extraNote}`
    );
  } else if (result.mode === "fallback") {
    showBanner(
      "info",
      (result.note || `Downloaded ${result.savedCount} file(s) to Downloads.`) + extraNote
    );
  }
}

function renderBatch(batch: ProcessedBatch, alreadySaved: boolean): void {
  currentBatch = batch;

  const resultsSection = getEl<HTMLElement>("results-section");
  const subjectEl = getEl<HTMLDivElement>("meta-subject");
  const fromEl = getEl<HTMLDivElement>("meta-from");
  const countEl = getEl<HTMLSpanElement>("files-count");
  const filesList = getEl<HTMLUListElement>("files-list");

  subjectEl.textContent = batch.subject;
  fromEl.textContent = batch.from ? `From: ${batch.from}` : "";
  fromEl.hidden = !batch.from;

  const totalCount = batch.allItems.length;
  countEl.textContent = `${totalCount} ${totalCount === 1 ? "file" : "files"}`;

  filesList.innerHTML = "";
  for (const item of batch.allItems) {
    const li = document.createElement("li");
    li.className = `file-item ${item.kind === "pdf" ? "file-item--pdf" : ""}`;

    const badge = document.createElement("span");
    badge.className = `file-item__badge ${
      item.kind === "pdf" ? "file-item__badge--pdf" : "file-item__badge--file"
    }`;
    badge.textContent = getFileExtensionLabel(item.name, item.kind);

    const info = document.createElement("div");
    info.className = "file-item__info";

    const nameEl = document.createElement("div");
    nameEl.className = "file-item__name";
    nameEl.textContent = item.name;
    nameEl.title = item.name;

    const metaEl = document.createElement("div");
    metaEl.className = "file-item__meta";

    const sizeSpan = document.createElement("span");
    sizeSpan.textContent = formatFileSize(item.size);
    metaEl.appendChild(sizeSpan);

    if (item.convertedFrom) {
      const pill = document.createElement("span");
      pill.className = "file-pill file-pill--converted";
      pill.textContent = `from ${item.convertedFrom}`;
      metaEl.appendChild(pill);
    } else if (item.fallbackNote) {
      const pill = document.createElement("span");
      pill.className = "file-pill file-pill--fallback";
      pill.textContent = item.fallbackNote;
      metaEl.appendChild(pill);
    }

    info.appendChild(nameEl);
    info.appendChild(metaEl);

    li.appendChild(badge);
    li.appendChild(info);
    filesList.appendChild(li);
  }

  resultsSection.hidden = false;
  void refreshFolderUi(alreadySaved);
}

function showStandbyForCurrentEmail(): void {
  // Cancel any in-flight conversion from the previous email and always hide any open Drag Pill
  extractionSeq += 1;
  currentBatch = null;
  setLoadingState(false);
  hideBanner();
  getEl<HTMLElement>("results-section").hidden = true;
  void hideLocalDragPill();

  const readySection = getEl<HTMLElement>("ready-section");
  const subjectEl = getEl<HTMLDivElement>("ready-subject");
  const fromEl = getEl<HTMLDivElement>("ready-from");
  const attEl = getEl<HTMLDivElement>("ready-attachments");
  const btnLabel = getEl<HTMLSpanElement>("btn-process-email-label");

  if (
    typeof Office === "undefined" ||
    !Office.context?.mailbox?.item
  ) {
    subjectEl.textContent = "Select an email to process";
    fromEl.textContent = "";
    fromEl.hidden = true;
    attEl.textContent = "";
    attEl.hidden = true;
    btnLabel.textContent = "Process Email";
    readySection.hidden = false;
    return;
  }

  const item = Office.context.mailbox.item as Office.MessageRead;
  const subject = (item.subject || "").trim() || "(No Subject)";
  const fromName = item.from?.displayName || item.from?.emailAddress || "";
  const rawAtts = Array.isArray(item.attachments)
    ? item.attachments.filter((a) => !a.isInline && a.attachmentType !== Office.MailboxEnums.AttachmentType.Cloud)
    : [];

  subjectEl.textContent = subject;
  fromEl.textContent = fromName ? `From: ${fromName}` : "";
  fromEl.hidden = !fromName;
  attEl.textContent =
    rawAtts.length === 0
      ? "Email PDF only (no file attachments)"
      : `Email PDF + ${rawAtts.length} ${rawAtts.length === 1 ? "attachment" : "attachments"}`;
  attEl.hidden = false;

  btnLabel.textContent = localHelperStatus.available
    ? "Process & Open Drag Window"
    : "Process Email";
  readySection.hidden = false;
}

async function processParsedEmail(parsed: ParsedEmail): Promise<void> {
  const mySeq = ++extractionSeq;
  currentBatch = null;
  getEl<HTMLElement>("ready-section").hidden = true;
  getEl<HTMLElement>("results-section").hidden = true;
  hideBanner();
  setLoadingState(true, "Generating email PDF...");

  try {
    const baseName = buildEmailBaseName(parsed.subject);
    const pdfFilename = `${baseName}.pdf`;

    const pdfItem = await generateEmailPdf(parsed, pdfFilename);
    if (mySeq !== extractionSeq) return;

    const usedNames = new Set<string>([pdfItem.name.toLowerCase()]);
    const processed = await processAttachmentsWithOptions(
      parsed.attachments,
      conversionOptions,
      usedNames,
      (stepMsg) => {
        if (mySeq === extractionSeq) {
          setLoadingState(true, stepMsg);
        }
      }
    );
    if (mySeq !== extractionSeq) return;

    const batch: ProcessedBatch = {
      folderName: baseName,
      subject: parsed.subject,
      from: parsed.from,
      to: parsed.to,
      cc: parsed.cc,
      dateDisplay: parsed.dateDisplay,
      parsedEmail: parsed,
      pdfItem,
      attachments: processed.files,
      allItems: [pdfItem, ...processed.files],
      fallbackNotes: processed.fallbackNotes,
      sourceFormat: "outlook-item",
    };

    const extraNote =
      batch.fallbackNotes.length > 0
        ? ` (${batch.fallbackNotes.length} file kept in original format.)`
        : "";

    // Seamless Mode 1: Hand straight to Drag-N-Go Local Helper -> instant Drag Window!
    if (localHelperStatus.available) {
      try {
        setLoadingState(true, "Opening Drag Window...");
        const staged = await stageBatchToLocalHelper(batch);
        if (mySeq !== extractionSeq) return;
        setLoadingState(false);
        showBanner(
          "success",
          `Ready! Grab the Drag Window above your clock to drop ${staged.fileCount} ${
            staged.fileCount === 1 ? "file" : "files"
          } into your browser.${extraNote}`
        );
        renderBatch(batch, true);
        return;
      } catch {
        localHelperStatus = { available: false };
      }
    }

    // Fallback Mode 2: Browser folder saving
    let autoSaved = false;
    try {
      setLoadingState(true, "Saving files...");
      const autoResult = await tryAutoSaveBatch(batch);
      if (mySeq !== extractionSeq) return;
      if (autoResult && autoResult.mode !== "cancelled") {
        autoSaved = true;
        showSaveOutcome(autoResult, batch.fallbackNotes);
      } else if (batch.fallbackNotes.length > 0) {
        showBanner("info", batch.fallbackNotes.join(" "));
      }
    } catch (saveErr: unknown) {
      const saveMsg =
        saveErr instanceof Error ? saveErr.message : "Could not save automatically.";
      showBanner("error", saveMsg);
    }

    setLoadingState(false);
    renderBatch(batch, autoSaved);
  } catch (err: unknown) {
    if (mySeq !== extractionSeq) return;
    setLoadingState(false);
    const msg =
      err instanceof Error ? err.message : "Could not process the selected email.";
    showBanner("error", msg);
  }
}

async function extractAndProcessSelectedEmail(): Promise<void> {
  if (isDialogFallbackMode && dialogParsedEmail) {
    await processParsedEmail(dialogParsedEmail);
    return;
  }

  const mySeq = ++extractionSeq;
  currentBatch = null;
  getEl<HTMLElement>("ready-section").hidden = true;
  getEl<HTMLElement>("results-section").hidden = true;
  hideBanner();
  setLoadingState(true, "Reading selected email...");

  try {
    const [helperCheck, parsed] = await Promise.all([
      checkLocalHelperAvailable(),
      readSelectedOutlookEmail(),
    ]);
    if (mySeq !== extractionSeq) return;
    localHelperStatus = helperCheck;
    await processParsedEmail(parsed);
  } catch (err: unknown) {
    if (mySeq !== extractionSeq) return;
    setLoadingState(false);
    const msg =
      err instanceof Error ? err.message : "Could not read the selected email.";
    showBanner("error", msg);
  }
}

async function handleSaveClick(): Promise<void> {
  if (!currentBatch || isBusy) return;

  const saveBtn = getEl<HTMLButtonElement>("btn-save-folder");
  const saveLabel = getEl<HTMLSpanElement>("btn-save-folder-label");

  saveBtn.disabled = true;
  saveLabel.textContent = "Saving...";
  hideBanner();

  try {
    const result = await saveBatchToFolder(currentBatch);
    if (result.mode === "cancelled") {
      await refreshFolderUi(false);
      return;
    }
    showSaveOutcome(result, currentBatch.fallbackNotes);
    await refreshFolderUi(true);
  } catch (err: unknown) {
    const msg =
      err instanceof Error ? err.message : "Failed to save files to folder.";
    showBanner("error", msg);
    await refreshFolderUi(false);
  } finally {
    saveBtn.disabled = false;
  }
}

async function handleShowPillClick(): Promise<void> {
  if (!currentBatch || isBusy) return;
  try {
    await reopenLocalDragPill();
  } catch {
    // If helper restarted since extraction, re-stage cleanly
    try {
      await stageBatchToLocalHelper(currentBatch);
    } catch (err: unknown) {
      const msg =
        err instanceof Error
          ? err.message
          : "Drag-N-Go Local Helper is not responding.";
      showBanner("error", msg);
    }
  }
}

async function handleOpenHelperFolderClick(): Promise<void> {
  if (!currentBatch || isBusy) return;
  try {
    await openLocalHelperFolder();
  } catch (err: unknown) {
    const msg =
      err instanceof Error
        ? err.message
        : "Could not open temp folder in File Explorer.";
    showBanner("error", msg);
  }
}

async function handleChooseFolderFromSettings(): Promise<void> {
  try {
    const folderName = await pickFolderInteractive();
    if (!folderName) return;
    await refreshFolderUi(false);
  } catch (err: unknown) {
    const msg =
      err instanceof Error ? err.message : "Could not select that folder.";
    setSettingsViewOpen(false);
    showBanner("error", msg);
  }
}

function selectSettingsTab(tabId: SettingsTabId): void {
  const tabs: SettingsTabId[] = ["settings", "about", "changelog"];
  for (const t of tabs) {
    const btn = getEl<HTMLButtonElement>(`tab-btn-${t}`);
    const panel = getEl<HTMLDivElement>(`tab-panel-${t}`);
    const active = t === tabId;
    btn.classList.toggle("tab-btn--active", active);
    btn.setAttribute("aria-selected", String(active));
    panel.hidden = !active;
  }
}

function setSettingsViewOpen(open: boolean): void {
  const mainView = getEl<HTMLElement>("main-view");
  const settingsView = getEl<HTMLElement>("settings-view");
  const settingsBtn = getEl<HTMLButtonElement>("btn-settings");

  mainView.hidden = open;
  settingsView.hidden = !open;
  settingsBtn.setAttribute("aria-expanded", String(open));

  if (open) {
    optionsDirtyWhileSettingsOpen = false;
    void checkLocalHelperAvailable().then((st) => {
      localHelperStatus = st;
      return refreshFolderUi(getEl<HTMLButtonElement>("btn-save-folder").hidden);
    });
  } else if (optionsDirtyWhileSettingsOpen) {
    optionsDirtyWhileSettingsOpen = false;
    void extractAndProcessSelectedEmail();
  }
}

function populateStaticAboutAndChangelog(): void {
  getEl<HTMLDivElement>("about-product-name").textContent = VERSION_INFO.productName;
  getEl<HTMLDivElement>("about-subtitle").textContent = VERSION_INFO.subtitle;
  getEl<HTMLElement>("about-version").textContent = VERSION_INFO.displayVersion;
  getEl<HTMLElement>("about-developer").textContent = VERSION_INFO.developer;
  const repoLink = getEl<HTMLAnchorElement>("about-repo-link");
  repoLink.href = VERSION_INFO.repoUrl;
  getEl<HTMLDivElement>("about-privacy").textContent = VERSION_INFO.privacySummary;

  const list = getEl<HTMLDivElement>("changelog-list");
  list.innerHTML = "";
  for (const entry of CHANGELOG_ENTRIES) {
    const card = document.createElement("div");
    card.className = "changelog-entry";

    const title = document.createElement("div");
    title.className = "changelog-entry__title";
    title.textContent = entry.versionTitle;

    const ul = document.createElement("ul");
    ul.className = "changelog-entry__bullets";
    for (const bullet of entry.bullets) {
      const li = document.createElement("li");
      li.textContent = bullet;
      ul.appendChild(li);
    }

    card.appendChild(title);
    card.appendChild(ul);
    list.appendChild(card);
  }
}

function syncCheckboxesFromOptions(): void {
  getEl<HTMLInputElement>("chk-convert-email").checked =
    conversionOptions.convertAttachedEmailToPdf;
  getEl<HTMLInputElement>("chk-convert-word").checked =
    conversionOptions.convertAttachedWordToPdf;
  getEl<HTMLInputElement>("chk-convert-excel").checked =
    conversionOptions.convertAttachedExcelToPdf;
  getEl<HTMLInputElement>("chk-convert-images").checked =
    conversionOptions.convertAttachedImagesToPdf;
}

function updateOption<K extends keyof ConversionOptions>(
  key: K,
  value: ConversionOptions[K]
): void {
  conversionOptions = {
    ...conversionOptions,
    [key]: value,
  };
  saveConversionOptions(conversionOptions);
  optionsDirtyWhileSettingsOpen = true;
}

function registerItemChangedListener(): void {
  try {
    if (
      typeof Office !== "undefined" &&
      Office.context?.mailbox &&
      typeof Office.context.mailbox.addHandlerAsync === "function" &&
      Office.EventType?.ItemChanged
    ) {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
        if (!getEl<HTMLElement>("settings-view").hidden) {
          return;
        }
        // When pinned, switch cleanly to Standby (1-click Process) instead of auto-processing every email read
        showStandbyForCurrentEmail();
      });
    }
  } catch {
    // Ignore if ItemChanged is unsupported in current host
  }
}

function wireUiEvents(): void {
  getEl<HTMLButtonElement>("btn-refresh").addEventListener("click", () => {
    setSettingsViewOpen(false);
    void extractAndProcessSelectedEmail();
  });

  getEl<HTMLButtonElement>("btn-settings").addEventListener("click", () => {
    const isCurrentlyOpen = !getEl<HTMLElement>("settings-view").hidden;
    setSettingsViewOpen(!isCurrentlyOpen);
  });

  getEl<HTMLButtonElement>("btn-settings-done").addEventListener("click", () => {
    setSettingsViewOpen(false);
  });

  getEl<HTMLButtonElement>("btn-choose-folder").addEventListener(
    "click",
    () => void handleChooseFolderFromSettings()
  );

  getEl<HTMLButtonElement>("btn-save-folder").addEventListener(
    "click",
    () => void handleSaveClick()
  );

  getEl<HTMLButtonElement>("btn-process-email").addEventListener(
    "click",
    () => void extractAndProcessSelectedEmail()
  );

  getEl<HTMLButtonElement>("btn-show-pill").addEventListener(
    "click",
    () => void handleShowPillClick()
  );

  getEl<HTMLButtonElement>("btn-helper-explorer").addEventListener(
    "click",
    () => void handleOpenHelperFolderClick()
  );

  getEl<HTMLButtonElement>("banner-close").addEventListener("click", hideBanner);

  (["settings", "about", "changelog"] as SettingsTabId[]).forEach((tabId) => {
    getEl<HTMLButtonElement>(`tab-btn-${tabId}`).addEventListener("click", () => {
      selectSettingsTab(tabId);
    });
  });

  getEl<HTMLInputElement>("chk-convert-email").addEventListener("change", (e) => {
    updateOption(
      "convertAttachedEmailToPdf",
      (e.target as HTMLInputElement).checked
    );
  });
  getEl<HTMLInputElement>("chk-convert-word").addEventListener("change", (e) => {
    updateOption(
      "convertAttachedWordToPdf",
      (e.target as HTMLInputElement).checked
    );
  });
  getEl<HTMLInputElement>("chk-convert-excel").addEventListener("change", (e) => {
    updateOption(
      "convertAttachedExcelToPdf",
      (e.target as HTMLInputElement).checked
    );
  });
  getEl<HTMLInputElement>("chk-convert-images").addEventListener("change", (e) => {
    updateOption(
      "convertAttachedImagesToPdf",
      (e.target as HTMLInputElement).checked
    );
  });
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

function initDialogFallbackReceiver(): void {
  localHelperStatus = { available: false };
  setLoadingState(true, "Loading selected email...");

  let meta: {
    subject: string;
    from: string;
    to: string;
    cc: string;
    dateDisplay: string;
    dateObj: Date | null;
  } = {
    subject: "(No Subject)",
    from: "",
    to: "",
    cc: "",
    dateDisplay: "",
    dateObj: null,
  };

  let htmlChunks: string[] = [];
  let textBody: string | null = null;
  const inlineAcc = new Map<number, { key: string; chunks: string[] }>();
  const attAcc = new Map<
    number,
    { name: string; mimeType: string; chunks: string[] }
  >();

  if (
    typeof Office !== "undefined" &&
    Office.context?.ui &&
    typeof Office.context.ui.addHandlerAsync === "function" &&
    Office.EventType?.DialogParentMessageReceived
  ) {
    Office.context.ui.addHandlerAsync(
      Office.EventType.DialogParentMessageReceived,
      (arg: { message: string }) => {
        try {
          const msg = JSON.parse(arg.message) as Record<string, unknown>;
          const type = String(msg.type || "");

          if (type === "email-meta") {
            const iso = typeof msg.dateIso === "string" ? msg.dateIso : null;
            meta = {
              subject: String(msg.subject || "(No Subject)"),
              from: String(msg.from || ""),
              to: String(msg.to || ""),
              cc: String(msg.cc || ""),
              dateDisplay: String(msg.dateDisplay || ""),
              dateObj: iso ? new Date(iso) : null,
            };
            htmlChunks = [];
            textBody = null;
            inlineAcc.clear();
            attAcc.clear();
            return;
          }

          if (type === "email-html-chunk") {
            const idx = Number(msg.chunkIndex || 0);
            htmlChunks[idx] = String(msg.data || "");
            return;
          }

          if (type === "email-text") {
            textBody = String(msg.data || "");
            return;
          }

          if (type === "email-inline-chunk") {
            const i = Number(msg.inlineIndex || 0);
            const c = Number(msg.chunkIndex || 0);
            let entry = inlineAcc.get(i);
            if (!entry) {
              entry = { key: String(msg.key || ""), chunks: [] };
              inlineAcc.set(i, entry);
            }
            entry.chunks[c] = String(msg.data || "");
            return;
          }

          if (type === "email-att-chunk") {
            const i = Number(msg.attIndex || 0);
            const c = Number(msg.chunkIndex || 0);
            let entry = attAcc.get(i);
            if (!entry) {
              entry = {
                name: String(msg.name || `attachment_${i + 1}`),
                mimeType: String(msg.mimeType || "application/octet-stream"),
                chunks: [],
              };
              attAcc.set(i, entry);
            }
            entry.chunks[c] = String(msg.data || "");
            return;
          }

          if (type === "email-end") {
            const inlineImages = new Map<string, string>();
            inlineAcc.forEach((v) => {
              if (v.key) inlineImages.set(v.key, v.chunks.join(""));
            });

            const attachments: ExtractedFile[] = [];
            const sortedAttKeys = Array.from(attAcc.keys()).sort((a, b) => a - b);
            for (const k of sortedAttKeys) {
              const v = attAcc.get(k);
              if (!v) continue;
              const blob = base64ToBlob(v.chunks.join(""), v.mimeType);
              attachments.push({
                id: generateItemId("att"),
                name: v.name,
                mimeType: v.mimeType,
                size: blob.size,
                blob,
                kind: "attachment",
              });
            }

            dialogParsedEmail = {
              subject: meta.subject,
              from: meta.from,
              to: meta.to,
              cc: meta.cc,
              dateDisplay: meta.dateDisplay,
              dateObj: meta.dateObj,
              htmlBody: htmlChunks.length > 0 ? htmlChunks.join("") : null,
              textBody,
              inlineImages,
              attachments,
            };

            void processParsedEmail(dialogParsedEmail);
          }
        } catch (err: unknown) {
          setLoadingState(false);
          showBanner(
            "error",
            err instanceof Error ? err.message : "Failed to receive email data."
          );
        }
      }
    );
  }

  try {
    if (
      typeof Office !== "undefined" &&
      Office.context?.ui &&
      typeof Office.context.ui.messageParent === "function"
    ) {
      Office.context.ui.messageParent(
        JSON.stringify({ type: "taskpane-dialog-ready" })
      );
    }
  } catch {
    // Ignore
  }
}

let initialized = false;

function bootstrap(): void {
  if (initialized) return;
  initialized = true;
  populateStaticAboutAndChangelog();
  syncCheckboxesFromOptions();
  wireUiEvents();
  void refreshFolderUi(false);

  if (isDialogFallbackMode) {
    initDialogFallbackReceiver();
    return;
  }

  registerItemChangedListener();
  void extractAndProcessSelectedEmail();
}

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(() => {
    bootstrap();
  });
} else {
  document.addEventListener("DOMContentLoaded", bootstrap);
}
