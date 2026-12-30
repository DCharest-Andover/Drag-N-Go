/*
 * Converts a ParsedEmail or styled HTML document (Word / Excel) into a faithful PDF Blob
 * via html2pdf.js while preserving original <style> blocks, tables, typography, and image sizing.
 */

import html2pdf from "html2pdf.js";
import type { ExtractedFile, ParsedEmail } from "./types";
import {
  escapeHtml,
  formatFileSize,
  generateItemId,
  normalizeContentId,
} from "./utils";

const BLOCKED_TAGS = new Set([
  "script",
  "iframe",
  "object",
  "embed",
  "applet",
  "base",
  "noscript",
]);

interface PreparedEmailDocument {
  rawStyles: string;
  scopedStyles: string;
  bodyHtml: string;
  bodyStyleAttr: string;
  bodyBgColor: string;
  bodyTextColor: string;
}

export interface HtmlToPdfOptions {
  orientation?: "portrait" | "landscape";
  convertedFrom?: string;
}

function resolveCidUrl(
  cidSrc: string,
  inlineImages: Map<string, string>
): string | null {
  const rawKey = cidSrc.replace(/^cid:/i, "");
  const normalized = normalizeContentId(rawKey);
  if (!normalized) return null;

  const exact = inlineImages.get(normalized);
  if (exact) return exact;

  try {
    const decoded = decodeURIComponent(normalized).toLowerCase();
    const decodedHit = inlineImages.get(decoded);
    if (decodedHit) return decodedHit;
  } catch {
    // Ignore invalid URI encoding
  }

  const atIdx = normalized.indexOf("@");
  if (atIdx > 0) {
    const prefixHit = inlineImages.get(normalized.slice(0, atIdx));
    if (prefixHit) return prefixHit;
  }

  return null;
}

function scopeEmailCss(rawCss: string, scopeClass: string): string {
  const cleaned = rawCss
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/@import\s+[^;]+;/gi, "");

  const scopeSelectorList = (selectorText: string): string => {
    return selectorText
      .split(",")
      .map((part) => part.trim())
      .filter(Boolean)
      .map((sel) => {
        if (/^(@|from\b|to\b|\d+%)/i.test(sel)) {
          return sel;
        }
        if (/^(html|body)(\b|[:.#\[])/i.test(sel)) {
          return sel.replace(/^(html|body)(?=\b|[:.#\[])/i, scopeClass);
        }
        return `${scopeClass} ${sel}`;
      })
      .join(", ");
  };

  let out = "";
  let i = 0;
  const len = cleaned.length;

  const processBlock = (endOnClosingBrace: boolean): void => {
    while (i < len) {
      while (i < len && /\s/.test(cleaned[i])) {
        out += cleaned[i];
        i += 1;
      }
      if (i >= len) break;
      if (endOnClosingBrace && cleaned[i] === "}") {
        out += "}";
        i += 1;
        return;
      }

      if (cleaned[i] === "@") {
        const start = i;
        while (i < len && cleaned[i] !== "{" && cleaned[i] !== ";") {
          i += 1;
        }
        const header = cleaned.slice(start, i);
        if (cleaned[i] === ";") {
          out += header + ";";
          i += 1;
          continue;
        }
        if (cleaned[i] === "{") {
          i += 1;
          const lowerHeader = header.trim().toLowerCase();
          if (
            lowerHeader.startsWith("@media") ||
            lowerHeader.startsWith("@supports")
          ) {
            out += header + "{";
            processBlock(true);
          } else {
            let depth = 1;
            const bodyStart = i;
            while (i < len && depth > 0) {
              if (cleaned[i] === "{") depth += 1;
              else if (cleaned[i] === "}") depth -= 1;
              i += 1;
            }
            const body = cleaned.slice(bodyStart, i - 1);
            if (!lowerHeader.startsWith("@page")) {
              out += `${header}{${body}}`;
            }
          }
          continue;
        }
        break;
      }

      const selStart = i;
      while (i < len && cleaned[i] !== "{" && cleaned[i] !== "}") {
        i += 1;
      }
      if (i >= len) break;
      if (cleaned[i] === "}") {
        if (endOnClosingBrace) {
          out += "}";
          i += 1;
          return;
        }
        i += 1;
        continue;
      }

      const selector = cleaned.slice(selStart, i).trim();
      i += 1;

      let depth = 1;
      const declStart = i;
      while (i < len && depth > 0) {
        if (cleaned[i] === "{") depth += 1;
        else if (cleaned[i] === "}") depth -= 1;
        i += 1;
      }
      const declarations = cleaned.slice(declStart, i - 1);

      if (selector) {
        out += `${scopeSelectorList(selector)} {${declarations}}`;
      }
    }
  };

  processBlock(false);
  return out;
}

function prepareEmailDocument(
  rawHtml: string,
  inlineImages: Map<string, string>
): PreparedEmailDocument {
  const parser = new DOMParser();
  const doc = parser.parseFromString(rawHtml, "text/html");

  const styleContents: string[] = [];
  const styleTags = Array.from(doc.querySelectorAll("style"));
  for (const styleTag of styleTags) {
    if (styleTag.textContent) {
      styleContents.push(styleTag.textContent);
    }
    styleTag.remove();
  }

  const rawStyles = styleContents.join("\n");
  const scopedStyles = rawStyles ? scopeEmailCss(rawStyles, ".pdf-email-body") : "";

  const bodyStyleAttr = doc.body.getAttribute("style") || "";
  const bodyBgColor = doc.body.getAttribute("bgcolor") || "";
  const bodyTextColor = doc.body.getAttribute("text") || "";

  const allElements = Array.from(doc.body.querySelectorAll("*"));
  for (const el of allElements) {
    const tag = el.tagName.toLowerCase();
    if (BLOCKED_TAGS.has(tag)) {
      el.remove();
      continue;
    }

    const attrs = Array.from(el.attributes);
    for (const attr of attrs) {
      const attrName = attr.name.toLowerCase();
      const attrVal = attr.value.trim();

      if (attrName.startsWith("on")) {
        el.removeAttribute(attr.name);
        continue;
      }

      if (
        (attrName === "href" || attrName === "src" || attrName === "xlink:href") &&
        /^\s*(javascript|vbscript):/i.test(attrVal)
      ) {
        el.removeAttribute(attr.name);
        continue;
      }
    }

    if (tag === "img") {
      const img = el as HTMLImageElement;
      const src = (img.getAttribute("src") || "").trim();
      if (/^cid:/i.test(src)) {
        const resolved = resolveCidUrl(src, inlineImages);
        if (resolved) {
          img.setAttribute("src", resolved);
        } else {
          img.remove();
          continue;
        }
      } else if (!src) {
        img.remove();
        continue;
      }
    }
  }

  return {
    rawStyles,
    scopedStyles,
    bodyHtml: doc.body.innerHTML,
    bodyStyleAttr,
    bodyBgColor,
    bodyTextColor,
  };
}

function buildOutlookPrintHeaderHtml(email: ParsedEmail): string {
  const attachmentSummary =
    email.attachments.length > 0
      ? email.attachments
          .map((a) => `${a.name} (${formatFileSize(a.size)})`)
          .join("; ")
      : "";

  const row = (label: string, value: string): string => {
    if (!value) return "";
    return `
      <tr>
        <td style="width:82px;padding:1.5px 10px 1.5px 0;font-weight:700;color:#000000;vertical-align:top;white-space:nowrap;font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:10pt;line-height:1.35;">${escapeHtml(label)}:</td>
        <td style="padding:1.5px 0;color:#000000;word-break:break-word;font-family:'Segoe UI',Calibri,Arial,sans-serif;font-size:10pt;line-height:1.35;">${escapeHtml(value)}</td>
      </tr>
    `;
  };

  return `
    <div class="outlook-print-header" style="margin:0 0 14px 0;padding:0 0 10px 0;border-bottom:1.5px solid #000000;background:#ffffff;color:#000000;font-family:'Segoe UI',Calibri,Arial,sans-serif;">
      <table style="width:100%;border-collapse:collapse;border:0;margin:0;padding:0;">
        ${row("From", email.from)}
        ${row("Sent", email.dateDisplay)}
        ${row("To", email.to)}
        ${row("Cc", email.cc)}
        ${row("Subject", email.subject)}
        ${row("Attachments", attachmentSummary)}
      </table>
    </div>
  `;
}

function buildPlainTextBodyHtml(text: string): string {
  return `<div style="font-family:Calibri,'Segoe UI',Arial,sans-serif;font-size:11pt;color:#000000;white-space:pre-wrap;word-wrap:break-word;">${escapeHtml(
    text
  )}</div>`;
}

function buildBodyContainerStyle(prepared: PreparedEmailDocument | null): string {
  const parts: string[] = [
    "font-family:Calibri,'Segoe UI',Arial,sans-serif",
    "font-size:11pt",
    "color:#000000",
    "background:#ffffff",
  ];
  if (prepared?.bodyBgColor) {
    parts.push(`background-color:${prepared.bodyBgColor}`);
  }
  if (prepared?.bodyTextColor) {
    parts.push(`color:${prepared.bodyTextColor}`);
  }
  if (prepared?.bodyStyleAttr) {
    parts.push(prepared.bodyStyleAttr);
  }
  return parts.join(";");
}

function buildPrintableEmailElement(email: ParsedEmail): HTMLDivElement {
  const prepared = email.htmlBody
    ? prepareEmailDocument(email.htmlBody, email.inlineImages)
    : null;

  const wrapper = document.createElement("div");
  wrapper.className = "pdf-email-wrapper";
  wrapper.style.position = "relative";
  wrapper.style.width = "100%";
  wrapper.style.background = "#ffffff";
  wrapper.style.color = "#000000";

  const bodyContent = prepared
    ? prepared.bodyHtml
    : buildPlainTextBodyHtml(email.textBody || "(Empty email body)");

  const bodyInlineStyle = buildBodyContainerStyle(prepared);

  wrapper.innerHTML = `
    <style>
      ${prepared?.scopedStyles || ""}
    </style>
    <div class="pdf-email-root" style="width:100%;background:#ffffff;">
      ${buildOutlookPrintHeaderHtml(email)}
      <div class="pdf-email-body" style="${escapeHtml(bodyInlineStyle)}">
        ${bodyContent}
      </div>
    </div>
  `;

  return wrapper;
}

/**
 * Builds a complete, self-contained HTML document (with embedded styles, Outlook print header,
 * and resolved data: inline images) suitable for native Edge headless Print-to-PDF conversion.
 */
export function buildStandaloneEmailHtml(email: ParsedEmail): string {
  const prepared = email.htmlBody
    ? prepareEmailDocument(email.htmlBody, email.inlineImages)
    : null;

  const bodyContent = prepared
    ? prepared.bodyHtml
    : buildPlainTextBodyHtml(email.textBody || "(Empty email body)");

  const bodyInlineStyle = buildBodyContainerStyle(prepared);

  return `<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <title>${escapeHtml(email.subject || "Email")}</title>
  <style>
    @page { size: letter portrait; margin: 0.45in; }
    html, body { margin: 0; padding: 0; background: #ffffff; color: #000000; }
    img { max-width: 100%; height: auto; }
    ${prepared?.scopedStyles || ""}
  </style>
</head>
<body>
  <div class="pdf-email-root" style="width:100%;background:#ffffff;">
    ${buildOutlookPrintHeaderHtml(email)}
    <div class="pdf-email-body" style="${escapeHtml(bodyInlineStyle)}">
      ${bodyContent}
    </div>
  </div>
</body>
</html>`;
}

async function prepareImagesForCapture(
  container: HTMLElement,
  maxPrintableWidthPx: number
): Promise<void> {
  const images = Array.from(container.querySelectorAll("img"));
  await Promise.all(
    images.map((img) => {
      const src = img.getAttribute("src") || "";
      return new Promise<void>((resolve) => {
        const probe = new Image();
        const timer = window.setTimeout(() => resolve(), 3000);
        probe.onload = () => {
          window.clearTimeout(timer);
          const explicitWidth = parseFloat(img.getAttribute("width") || "0");
          const effectiveWidth = explicitWidth || probe.naturalWidth;
          if (effectiveWidth > maxPrintableWidthPx) {
            img.style.maxWidth = "100%";
            img.style.height = "auto";
          }
          resolve();
        };
        probe.onerror = () => {
          window.clearTimeout(timer);
          if (src.startsWith("data:")) {
            img.remove();
          }
          resolve();
        };
        if (!src.startsWith("data:")) {
          probe.crossOrigin = "anonymous";
        }
        probe.src = src;
      });
    })
  );
}

async function renderDomElementToPdfBlob(
  printable: HTMLElement,
  pdfFilename: string,
  orientation: "portrait" | "landscape" = "portrait"
): Promise<Blob> {
  const isLandscape = orientation === "landscape";
  const pageWidthPx = isLandscape ? 1056 : 816; // 11in or 8.5in at 96dpi
  const printableWidthPx = isLandscape ? 960 : 720; // minus 0.5in margins each side

  await prepareImagesForCapture(printable, printableWidthPx);

  // Measure rendered height briefly so huge Word docs / email threads never exceed
  // Chromium's ~16,384px max <canvas> height (which produces blank PDFs at scale: 2).
  let captureScale = 2;
  try {
    const probe = document.createElement("div");
    probe.style.position = "fixed";
    probe.style.left = "-99999px";
    probe.style.top = "0";
    probe.style.width = `${printableWidthPx}px`;
    probe.style.visibility = "hidden";
    probe.appendChild(printable.cloneNode(true));
    document.body.appendChild(probe);
    const measuredH = probe.scrollHeight || 0;
    document.body.removeChild(probe);

    const MAX_SAFE_CANVAS_PX = 14000;
    if (measuredH * 2 > MAX_SAFE_CANVAS_PX && measuredH > 0) {
      captureScale = Math.max(0.75, Math.min(1.5, MAX_SAFE_CANVAS_PX / measuredH));
    }
  } catch {
    captureScale = 2;
  }

  const worker = html2pdf()
    .set({
      margin: [0.5, 0.5, 0.5, 0.5],
      filename: pdfFilename,
      image: { type: "jpeg", quality: 0.96 },
      enableLinks: true,
      html2canvas: {
        scale: captureScale,
        useCORS: true,
        allowTaint: false,
        logging: false,
        imageTimeout: 5000,
        backgroundColor: "#ffffff",
        scrollX: 0,
        scrollY: 0,
        windowWidth: pageWidthPx,
        onclone: (clonedDoc: Document) => {
          const overlay = clonedDoc.querySelector(
            ".html2pdf__overlay"
          ) as HTMLElement | null;
          if (overlay) {
            overlay.style.opacity = "1";
            overlay.style.overflow = "visible";
            overlay.style.width = `${pageWidthPx}px`;
            overlay.style.height = "auto";
            overlay.style.backgroundColor = "#ffffff";
          }
          const container = clonedDoc.querySelector(
            ".html2pdf__container"
          ) as HTMLElement | null;
          if (container) {
            container.style.position = "relative";
            container.style.margin = "0";
          }
        },
      },
      jsPDF: {
        unit: "in",
        format: "letter",
        orientation,
      },
    })
    .from(printable);

  return worker.outputPdf("blob");
}

/**
 * Generates a PDF ExtractedFile from a ParsedEmail using html2pdf.js.
 */
export async function generateEmailPdf(
  email: ParsedEmail,
  pdfFilename: string,
  convertedFrom?: string
): Promise<ExtractedFile> {
  const printable = buildPrintableEmailElement(email);
  const pdfBlob = await renderDomElementToPdfBlob(printable, pdfFilename, "portrait");

  return {
    id: generateItemId("pdf"),
    name: pdfFilename,
    mimeType: "application/pdf",
    size: pdfBlob.size,
    blob: pdfBlob,
    kind: "pdf",
    convertedFrom,
  };
}

/**
 * Renders a pre-styled HTML fragment (e.g. converted Word or Excel document) into a PDF ExtractedFile.
 */
export async function renderHtmlDocumentToPdf(
  styledHtml: string,
  pdfFilename: string,
  options: HtmlToPdfOptions = {}
): Promise<ExtractedFile> {
  const wrapper = document.createElement("div");
  wrapper.style.position = "relative";
  wrapper.style.width = "100%";
  wrapper.style.background = "#ffffff";
  wrapper.style.color = "#1b1f23";
  wrapper.innerHTML = styledHtml;

  const pdfBlob = await renderDomElementToPdfBlob(
    wrapper,
    pdfFilename,
    options.orientation || "portrait"
  );

  return {
    id: generateItemId("pdf"),
    name: pdfFilename,
    mimeType: "application/pdf",
    size: pdfBlob.size,
    blob: pdfBlob,
    kind: "pdf",
    convertedFrom: options.convertedFrom,
  };
}
