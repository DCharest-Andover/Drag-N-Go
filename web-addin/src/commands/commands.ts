/*
 * Drag-N-Go UI-less Ribbon Command (ExecuteFunction).
 * Clicking the single "Drag-N-Go" button in Outlook (zero dropdown!):
 *  1. When Drag-N-Go Local Helper is running on Windows (127.0.0.1:47291):
 *     Runs invisibly — NO side pane or popup opens! Hands the email & attachments
 *     locally to DragNGoHelper.exe and pops ONLY the Drag Window above the clock.
 *  2. When Local Helper is NOT running (Mac / Windows without helper):
 *     Automatically opens the top-level Drag-N-Go Browser Window (with full Settings ⚙,
 *     Export Options, About/Changelog, and automatic <Email Subject> folder saving).
 */

/* global Office, window */

import { isOle2Binary, parseEmlBuffer, parseMsgBuffer } from "../taskpane/emailParser";
import {
  checkLocalHelperAvailable,
  stageNativeEmailToLocalHelper,
  type HelperHtmlDoc,
} from "../taskpane/localHelperClient";
import { readSelectedOutlookEmail } from "../taskpane/outlookItemReader";
import { buildStandaloneEmailHtml } from "../taskpane/pdfGenerator";
import { loadConversionOptions } from "../taskpane/settings";
import type { ConversionOptions, ExtractedFile, ParsedEmail } from "../taskpane/types";
import {
  buildEmailBaseName,
  deduplicateFileName,
  getFileExtension,
  replaceFileExtension,
  uint8ArrayToBase64,
} from "../taskpane/utils";

const NOTIFICATION_KEY = "DragNGoQuickStatus";
const MAX_EMAIL_DEPTH = 4;
const DIALOG_CHUNK_CHARS = 240_000;

function showItemNotification(
  message: string,
  kind: "progress" | "info" | "error"
): void {
  try {
    const item = Office.context?.mailbox?.item;
    if (!item?.notificationMessages) return;

    if (kind === "progress") {
      item.notificationMessages.replaceAsync(NOTIFICATION_KEY, {
        type: Office.MailboxEnums.ItemNotificationMessageType.ProgressIndicator,
        message,
      });
    } else if (kind === "error") {
      item.notificationMessages.replaceAsync(NOTIFICATION_KEY, {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message,
      });
    } else {
      item.notificationMessages.replaceAsync(NOTIFICATION_KEY, {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message,
        icon: "Icon.16x16",
        persistent: false,
      });
    }
  } catch {
    // Ignore notification errors in hosts that restrict them
  }
}

function clearItemNotification(): void {
  try {
    Office.context?.mailbox?.item?.notificationMessages?.removeAsync(NOTIFICATION_KEY);
  } catch {
    // Ignore
  }
}

async function collectEmailHtmlAndAttachments(
  attachments: ExtractedFile[],
  options: ConversionOptions,
  usedNames: Set<string>,
  htmlDocs: HelperHtmlDoc[],
  finalAttachments: ExtractedFile[],
  depth = 0
): Promise<void> {
  for (const att of attachments) {
    const ext = getFileExtension(att.name);
    const lowerMime = (att.mimeType || "").toLowerCase();
    const isEmailAtt =
      ext === "msg" ||
      ext === "eml" ||
      lowerMime === "message/rfc822" ||
      lowerMime.includes("ms-outlook");

    if (isEmailAtt && options.convertAttachedEmailToPdf && depth < MAX_EMAIL_DEPTH) {
      try {
        const buffer = await att.blob.arrayBuffer();
        const isMsg =
          ext === "msg" ||
          lowerMime.includes("ms-outlook") ||
          (ext !== "eml" && isOle2Binary(buffer));

        const parsedInner = isMsg
          ? parseMsgBuffer(buffer)
          : await parseEmlBuffer(buffer);

        const subjectBase =
          parsedInner.subject && parsedInner.subject !== "(No Subject)"
            ? buildEmailBaseName(parsedInner.subject)
            : replaceFileExtension(att.name, "pdf").replace(/\.pdf$/i, "");
        const innerPdfName = deduplicateFileName(`${subjectBase}.pdf`, usedNames);

        htmlDocs.push({
          name: innerPdfName,
          html: buildStandaloneEmailHtml(parsedInner),
        });

        if (parsedInner.attachments.length > 0) {
          await collectEmailHtmlAndAttachments(
            parsedInner.attachments,
            options,
            usedNames,
            htmlDocs,
            finalAttachments,
            depth + 1
          );
        }
        continue;
      } catch {
        // Safe fallback: keep original .msg / .eml attachment
      }
    }

    const safeName = deduplicateFileName(att.name, usedNames);
    finalAttachments.push({
      ...att,
      name: safeName,
    });
  }
}

async function streamParsedEmailToDialog(
  dialog: Office.Dialog,
  email: ParsedEmail
): Promise<void> {
  const send = (obj: Record<string, unknown>): void => {
    dialog.messageChild(JSON.stringify(obj));
  };

  // Send metadata first
  send({
    type: "email-meta",
    subject: email.subject,
    from: email.from,
    to: email.to,
    cc: email.cc,
    dateDisplay: email.dateDisplay,
    dateIso: email.dateObj ? email.dateObj.toISOString() : null,
    attachmentCount: email.attachments.length,
  });

  // Stream HTML body in chunks (emails can have large embedded CSS/markup)
  if (email.htmlBody) {
    const totalChunks = Math.max(
      1,
      Math.ceil(email.htmlBody.length / DIALOG_CHUNK_CHARS)
    );
    for (let c = 0; c < totalChunks; c += 1) {
      send({
        type: "email-html-chunk",
        chunkIndex: c,
        totalChunks,
        data: email.htmlBody.slice(
          c * DIALOG_CHUNK_CHARS,
          (c + 1) * DIALOG_CHUNK_CHARS
        ),
      });
    }
  } else if (email.textBody) {
    send({
      type: "email-text",
      data: email.textBody,
    });
  }

  // Stream inline CID images
  const inlineEntries = Array.from(email.inlineImages.entries());
  for (let idx = 0; idx < inlineEntries.length; idx += 1) {
    const [key, dataUrl] = inlineEntries[idx];
    const totalChunks = Math.max(
      1,
      Math.ceil(dataUrl.length / DIALOG_CHUNK_CHARS)
    );
    for (let c = 0; c < totalChunks; c += 1) {
      send({
        type: "email-inline-chunk",
        inlineIndex: idx,
        key,
        chunkIndex: c,
        totalChunks,
        data: dataUrl.slice(
          c * DIALOG_CHUNK_CHARS,
          (c + 1) * DIALOG_CHUNK_CHARS
        ),
      });
    }
  }

  // Stream binary attachments in chunks
  for (let i = 0; i < email.attachments.length; i += 1) {
    const att = email.attachments[i];
    const buf = await att.blob.arrayBuffer();
    const b64 = uint8ArrayToBase64(new Uint8Array(buf));
    const totalChunks = Math.max(1, Math.ceil(b64.length / DIALOG_CHUNK_CHARS));
    for (let c = 0; c < totalChunks; c += 1) {
      send({
        type: "email-att-chunk",
        attIndex: i,
        name: att.name,
        mimeType: att.mimeType || "application/octet-stream",
        chunkIndex: c,
        totalChunks,
        data: b64.slice(c * DIALOG_CHUNK_CHARS, (c + 1) * DIALOG_CHUNK_CHARS),
      });
    }
  }

  send({ type: "email-end" });
}

function openBrowserFallbackDialog(email: ParsedEmail): Promise<void> {
  return new Promise((resolve, reject) => {
    const url = new URL("./taskpane.html?mode=dialog", window.location.href).toString();

    const handleOpen = (asyncResult: Office.AsyncResult<Office.Dialog>): void => {
      if (asyncResult.status !== Office.AsyncResultStatus.Succeeded) {
        reject(
          new Error(
            asyncResult.error?.message ||
              "Could not open Drag-N-Go window. Please allow popups for Outlook."
          )
        );
        return;
      }

      clearItemNotification();

      const dialog = asyncResult.value;
      let settled = false;
      let streamed = false;

      const done = (): void => {
        if (settled) return;
        settled = true;
        resolve();
      };

      dialog.addEventHandler(
        Office.EventType.DialogMessageReceived,
        (arg: { message: string } | { error: number }) => {
          if (!("message" in arg)) return;
          try {
            const payload = JSON.parse(arg.message) as { type?: string };
            if (payload.type === "taskpane-dialog-ready" && !streamed) {
              streamed = true;
              void streamParsedEmailToDialog(dialog, email).catch(() => {
                // Dialog will surface any timeout/error cleanly
              });
              return;
            }
            if (payload.type === "close-dialog") {
              try {
                dialog.close();
              } catch {
                // Ignore
              }
              done();
            }
          } catch {
            // Ignore malformed messages
          }
        }
      );

      dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
        done();
      });
    };

    Office.context.ui.displayDialogAsync(
      url,
      { height: 70, width: 38, displayInIframe: false, promptBeforeOpen: false },
      (firstResult) => {
        if (firstResult.status === Office.AsyncResultStatus.Succeeded) {
          handleOpen(firstResult);
          return;
        }
        const code = firstResult.error?.code;
        if (code === 12005 || code === 12009 || code === 12004) {
          Office.context.ui.displayDialogAsync(
            url,
            { height: 70, width: 38, displayInIframe: false, promptBeforeOpen: true },
            handleOpen
          );
          return;
        }
        handleOpen(firstResult);
      }
    );
  });
}

export async function quickDragEmail(
  event: Office.AddinCommands.Event
): Promise<void> {
  try {
    showItemNotification("Drag-N-Go: Preparing files...", "progress");

    const [helperStatus, parsed] = await Promise.all([
      checkLocalHelperAvailable(900),
      readSelectedOutlookEmail(),
    ]);

    // Mode 1: Local Windows Helper is running -> zero popups, instant Drag Window above clock!
    if (helperStatus.available) {
      const fallbackOpts = loadConversionOptions();
      const options: ConversionOptions = {
        convertAttachedEmailToPdf:
          typeof helperStatus.convertEmail === "boolean"
            ? helperStatus.convertEmail
            : fallbackOpts.convertAttachedEmailToPdf,
        convertAttachedWordToPdf:
          typeof helperStatus.convertWord === "boolean"
            ? helperStatus.convertWord
            : fallbackOpts.convertAttachedWordToPdf,
        convertAttachedExcelToPdf:
          typeof helperStatus.convertExcel === "boolean"
            ? helperStatus.convertExcel
            : fallbackOpts.convertAttachedExcelToPdf,
        convertAttachedImagesToPdf:
          typeof helperStatus.convertImages === "boolean"
            ? helperStatus.convertImages
            : fallbackOpts.convertAttachedImagesToPdf,
      };

      const baseName = buildEmailBaseName(parsed.subject);
      const mainPdfName = `${baseName}.pdf`;
      const usedNames = new Set<string>([mainPdfName.toLowerCase()]);

      const htmlDocs: HelperHtmlDoc[] = [
        {
          name: mainPdfName,
          html: buildStandaloneEmailHtml(parsed),
        },
      ];
      const finalAttachments: ExtractedFile[] = [];

      await collectEmailHtmlAndAttachments(
        parsed.attachments,
        options,
        usedNames,
        htmlDocs,
        finalAttachments,
        0
      );

      await stageNativeEmailToLocalHelper(
        baseName,
        htmlDocs,
        finalAttachments,
        options
      );

      clearItemNotification();
      return;
    }

    // Mode 2: Local Windows Helper NOT installed (Mac / browser-only PC) ->
    // Open top-level Drag-N-Go Browser Window with full Settings (⚙) & automatic folder saving!
    await openBrowserFallbackDialog(parsed);
  } catch (err: unknown) {
    const msg =
      err instanceof Error ? err.message : "Could not process the selected email.";
    showItemNotification(`Drag-N-Go: ${msg}`, "error");
  } finally {
    try {
      event.completed();
    } catch {
      // Ignore
    }
  }
}

// Expose globally for Classic Outlook ExecuteFunction compatibility
(window as unknown as { quickDragEmail?: typeof quickDragEmail }).quickDragEmail =
  quickDragEmail;

if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(() => {
    if (Office.actions && typeof Office.actions.associate === "function") {
      Office.actions.associate("quickDragEmail", quickDragEmail);
    }
  });
}
