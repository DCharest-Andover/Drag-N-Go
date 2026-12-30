/*
 * Local in-browser attachment converters (parity with Drag-N-Go Classic v1.3):
 *  1. Attached emails (.msg, .eml) -> PDF + recursive inner attachment extraction
 *  2. Attached Word docs (.docx, .rtf, .doc) -> PDF (mammoth / RTF parser; legacy .doc safe fallback)
 *  3. Attached Excel & CSV docs (.xlsx, .xls, .xlsm, .xlsb, .csv) -> PDF (SheetJS -> HTML tables)
 *  4. Attached images (HEIC/HEIF, JPG, PNG, GIF, multi-page TIFF, WebP, BMP) -> PDF (jsPDF + utif2 + heic2any)
 *
 * Safe fallback: password-protected, legacy binary .doc, or unreadable files automatically
 * keep their original attachment instead of failing the export.
 */

import { jsPDF } from "jspdf";
import {
  decodeBytesWithCodepage,
  extractHtmlFromRtfString,
  isOle2Binary,
  parseEmlBuffer,
  parseMsgBuffer,
} from "./emailParser";
import { convertExcelAttachmentToVectorPdf } from "./excelToPdf";
import { generateEmailPdf, renderHtmlDocumentToPdf } from "./pdfGenerator";
import type { ConversionOptions, ExtractedFile } from "./types";
import {
  buildEmailBaseName,
  deduplicateFileName,
  escapeHtml,
  generateItemId,
  getFileExtension,
  replaceFileExtension,
} from "./utils";

const MAX_ATTACHED_EMAIL_DEPTH = 4;

const EMAIL_EXTENSIONS = new Set(["msg", "eml"]);
const WORD_EXTENSIONS = new Set(["docx", "rtf", "doc"]);
const EXCEL_EXTENSIONS = new Set(["xlsx", "xls", "xlsm", "xlsb", "csv"]);
const IMAGE_EXTENSIONS = new Set([
  "heic",
  "heif",
  "jpg",
  "jpeg",
  "png",
  "gif",
  "tif",
  "tiff",
  "webp",
  "bmp",
]);

export interface AttachmentProcessingResult {
  files: ExtractedFile[];
  fallbackNotes: string[];
}

function isZipSignature(buffer: ArrayBuffer): boolean {
  if (buffer.byteLength < 4) return false;
  const view = new Uint8Array(buffer, 0, 4);
  return view[0] === 0x50 && view[1] === 0x4b && view[2] === 0x03 && view[3] === 0x04;
}

function isRtfText(buffer: ArrayBuffer): boolean {
  const slice = new Uint8Array(buffer, 0, Math.min(32, buffer.byteLength));
  const head = new TextDecoder("ascii", { fatal: false }).decode(slice).trimStart();
  return head.startsWith("{\\rtf");
}

/**
 * Lightweight pure-JS RTF-to-HTML converter for standard .rtf Word documents.
 */
function rtfToCleanHtml(rtf: string): string {
  const embeddedHtml = extractHtmlFromRtfString(rtf, 1252);
  if (embeddedHtml) {
    return embeddedHtml;
  }

  const out: string[] = [];
  const len = rtf.length;
  let i = 0;

  interface RtfGroup {
    ignore: boolean;
    bold: boolean;
    italic: boolean;
    underline: boolean;
  }

  const stack: RtfGroup[] = [
    { ignore: false, bold: false, italic: false, underline: false },
  ];

  const current = (): RtfGroup => stack[stack.length - 1];
  const isIgnored = (): boolean => stack.some((s) => s.ignore);

  const SKIP_DESTS = new Set([
    "fonttbl",
    "colortbl",
    "stylesheet",
    "info",
    "pict",
    "object",
    "header",
    "footer",
    "headerl",
    "headerr",
    "headerf",
    "footerl",
    "footerr",
    "footerf",
    "listtable",
    "listoverridetable",
    "fldinst",
    "xmlnstbl",
    "rsidtbl",
    "generator",
    "themedata",
    "colorschememapping",
    "latentstyles",
    "datastore",
  ]);

  let openBold = false;
  let openItalic = false;
  let openUnderline = false;

  const syncInlineStyles = (): void => {
    const g = current();
    if (openUnderline && !g.underline) {
      out.push("</u>");
      openUnderline = false;
    }
    if (openItalic && !g.italic) {
      out.push("</em>");
      openItalic = false;
    }
    if (openBold && !g.bold) {
      out.push("</strong>");
      openBold = false;
    }
    if (!openBold && g.bold) {
      out.push("<strong>");
      openBold = true;
    }
    if (!openItalic && g.italic) {
      out.push("<em>");
      openItalic = true;
    }
    if (!openUnderline && g.underline) {
      out.push("<u>");
      openUnderline = true;
    }
  };

  const emitText = (txt: string): void => {
    if (!txt || isIgnored()) return;
    syncInlineStyles();
    out.push(escapeHtml(txt));
  };

  while (i < len) {
    const ch = rtf[i];

    if (ch === "{") {
      const parent = current();
      stack.push({ ...parent });
      i += 1;

      if (rtf[i] === "\\" && rtf[i + 1] === "*" && rtf[i + 2] === "\\") {
        current().ignore = true;
        i += 3;
      } else if (rtf[i] === "\\") {
        let destEnd = i + 1;
        while (destEnd < len && /[a-zA-Z]/.test(rtf[destEnd])) destEnd += 1;
        const dest = rtf.slice(i + 1, destEnd).toLowerCase();
        if (SKIP_DESTS.has(dest)) {
          current().ignore = true;
        }
      }
      continue;
    }

    if (ch === "}") {
      if (stack.length > 1) {
        stack.pop();
      }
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
        emitText(next);
        i += 2;
        continue;
      }

      if (next === "'" && i + 3 < len) {
        const byteVal = parseInt(rtf.slice(i + 2, i + 4), 16);
        if (!Number.isNaN(byteVal)) {
          emitText(decodeBytesWithCodepage(new Uint8Array([byteVal]), 1252));
        }
        i += 4;
        continue;
      }

      if (next === "~") {
        if (!isIgnored()) {
          syncInlineStyles();
          out.push("&nbsp;");
        }
        i += 2;
        continue;
      }

      if (next === "\r" || next === "\n") {
        if (!isIgnored()) out.push("<br/>");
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

        if (!isIgnored()) {
          if (word === "par") {
            out.push("<br/>");
          } else if (word === "line") {
            out.push("<br/>");
          } else if (word === "tab") {
            out.push("&nbsp;&nbsp;&nbsp;&nbsp;");
          } else if (word === "b") {
            current().bold = !hasParam || param !== 0;
          } else if (word === "i") {
            current().italic = !hasParam || param !== 0;
          } else if (word === "ul") {
            current().underline = !hasParam || param !== 0;
          } else if (word === "ulnone") {
            current().underline = false;
          } else if (word === "plain") {
            current().bold = false;
            current().italic = false;
            current().underline = false;
          } else if (word === "u" && !Number.isNaN(param)) {
            const codeUnit = param < 0 ? param + 65536 : param;
            emitText(String.fromCharCode(codeUnit));
            if (rtf[i] === "\\" && rtf[i + 1] === "'") i += 4;
            else if (i < len && rtf[i] !== "{" && rtf[i] !== "}") i += 1;
          } else if (word === "lquote") emitText("\u2018");
          else if (word === "rquote") emitText("\u2019");
          else if (word === "ldblquote") emitText("\u201c");
          else if (word === "rdblquote") emitText("\u201d");
          else if (word === "endash") emitText("\u2013");
          else if (word === "emdash") emitText("\u2014");
          else if (word === "bullet") emitText("\u2022 ");
        }
        continue;
      }

      i += 2;
      continue;
    }

    emitText(ch);
    i += 1;
  }

  if (openUnderline) out.push("</u>");
  if (openItalic) out.push("</em>");
  if (openBold) out.push("</strong>");

  return out.join("").trim();
}

async function convertWordAttachmentToPdf(
  file: ExtractedFile,
  ext: string
): Promise<ExtractedFile> {
  const buffer = await file.blob.arrayBuffer();
  let bodyHtml = "";

  if (isZipSignature(buffer) || ext === "docx") {
    if (!isZipSignature(buffer)) {
      throw new Error("File is encrypted or not a valid .docx archive.");
    }
    const mammoth = await import("mammoth/mammoth.browser");
    const result = await mammoth.convertToHtml({ arrayBuffer: buffer });
    bodyHtml = result.value || "";
  } else if (isRtfText(buffer) || ext === "rtf") {
    const rtfText = decodeBytesWithCodepage(new Uint8Array(buffer), 1252);
    if (!rtfText.trimStart().startsWith("{\\rtf")) {
      throw new Error("Unrecognized RTF header.");
    }
    bodyHtml = rtfToCleanHtml(rtfText);
  } else if (ext === "doc" && isOle2Binary(buffer)) {
    throw new Error("LEGACY_DOC");
  } else {
    throw new Error("Unsupported Word document format.");
  }

  if (!bodyHtml.trim()) {
    throw new Error("Converted Word document produced no visible content.");
  }

  const styledHtml = `
    <style>
      .word-doc-root {
        font-family: Calibri, 'Segoe UI', Arial, sans-serif;
        font-size: 11pt;
        line-height: 1.45;
        color: #111111;
        background: #ffffff;
        word-wrap: break-word;
      }
      .word-doc-root h1 { font-size: 18pt; margin: 14px 0 6px; color: #1b1f23; }
      .word-doc-root h2 { font-size: 14pt; margin: 12px 0 5px; color: #1b1f23; }
      .word-doc-root h3 { font-size: 12pt; margin: 10px 0 4px; color: #1b1f23; }
      .word-doc-root p { margin: 0 0 8px 0; }
      .word-doc-root table {
        border-collapse: collapse;
        width: 100%;
        margin: 10px 0;
        font-size: 10pt;
      }
      .word-doc-root th, .word-doc-root td {
        border: 1px solid #c7cdd4;
        padding: 5px 7px;
        vertical-align: top;
        text-align: left;
      }
      .word-doc-root th {
        background: #f0f2f5;
        font-weight: 600;
      }
      .word-doc-root img {
        max-width: 100%;
        height: auto;
      }
      .word-doc-root ul, .word-doc-root ol {
        margin: 4px 0 8px 20px;
        padding: 0;
      }
    </style>
    <div class="word-doc-root">${bodyHtml}</div>
  `;

  const pdfName = replaceFileExtension(file.name, "pdf");
  return renderHtmlDocumentToPdf(styledHtml, pdfName, {
    orientation: "portrait",
    convertedFrom: ext.toUpperCase(),
  });
}

async function convertExcelAttachmentToPdf(
  file: ExtractedFile,
  ext: string
): Promise<ExtractedFile> {
  return convertExcelAttachmentToVectorPdf(file, ext);
}

interface RenderedCanvasFrame {
  dataUrl: string;
  width: number;
  height: number;
}

const MAX_IMAGE_CANVAS_EDGE = 2400;

function scaleDimensions(
  width: number,
  height: number,
  maxEdge: number
): { width: number; height: number } {
  if (width <= maxEdge && height <= maxEdge) {
    return { width, height };
  }
  const ratio = Math.min(maxEdge / width, maxEdge / height);
  return {
    width: Math.max(1, Math.round(width * ratio)),
    height: Math.max(1, Math.round(height * ratio)),
  };
}

async function decodeStandardImageBlobToFrame(blob: Blob): Promise<RenderedCanvasFrame> {
  // Prefer createImageBitmap because Chromium/Edge applies EXIF upright orientation automatically.
  if (typeof createImageBitmap === "function") {
    try {
      const bitmap = await createImageBitmap(blob);
      try {
        const dims = scaleDimensions(
          bitmap.width,
          bitmap.height,
          MAX_IMAGE_CANVAS_EDGE
        );
        const canvas = document.createElement("canvas");
        canvas.width = dims.width;
        canvas.height = dims.height;
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("Canvas 2D context unavailable.");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, dims.width, dims.height);
        ctx.drawImage(bitmap, 0, 0, dims.width, dims.height);
        return {
          dataUrl: canvas.toDataURL("image/jpeg", 0.92),
          width: dims.width,
          height: dims.height,
        };
      } finally {
        bitmap.close();
      }
    } catch {
      // Fall through to HTMLImageElement decoder
    }
  }

  const objectUrl = URL.createObjectURL(blob);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Browser failed to decode image."));
      el.src = objectUrl;
    });

    const dims = scaleDimensions(
      img.naturalWidth || img.width,
      img.naturalHeight || img.height,
      MAX_IMAGE_CANVAS_EDGE
    );
    const canvas = document.createElement("canvas");
    canvas.width = dims.width;
    canvas.height = dims.height;
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("Canvas 2D context unavailable.");
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, dims.width, dims.height);
    ctx.drawImage(img, 0, 0, dims.width, dims.height);

    return {
      dataUrl: canvas.toDataURL("image/jpeg", 0.92),
      width: dims.width,
      height: dims.height,
    };
  } finally {
    URL.revokeObjectURL(objectUrl);
  }
}

async function decodeTiffToFrames(buffer: ArrayBuffer): Promise<RenderedCanvasFrame[]> {
  const UTIF = await import("utif2");
  const ifds = UTIF.decode(buffer);
  if (!ifds || ifds.length === 0) {
    throw new Error("TIFF contains no image frames.");
  }

  const frames: RenderedCanvasFrame[] = [];
  for (const ifd of ifds) {
    UTIF.decodeImage(buffer, ifd);
    const rgba = UTIF.toRGBA8(ifd);
    const srcW = ifd.width;
    const srcH = ifd.height;
    if (!srcW || !srcH || !rgba || rgba.length === 0) {
      continue;
    }

    const srcCanvas = document.createElement("canvas");
    srcCanvas.width = srcW;
    srcCanvas.height = srcH;
    const srcCtx = srcCanvas.getContext("2d");
    if (!srcCtx) continue;
    const imgData = srcCtx.createImageData(srcW, srcH);
    imgData.data.set(rgba);
    srcCtx.putImageData(imgData, 0, 0);

    const dims = scaleDimensions(srcW, srcH, MAX_IMAGE_CANVAS_EDGE);
    const outCanvas = document.createElement("canvas");
    outCanvas.width = dims.width;
    outCanvas.height = dims.height;
    const outCtx = outCanvas.getContext("2d");
    if (!outCtx) continue;
    outCtx.fillStyle = "#ffffff";
    outCtx.fillRect(0, 0, dims.width, dims.height);
    outCtx.drawImage(srcCanvas, 0, 0, dims.width, dims.height);

    frames.push({
      dataUrl: outCanvas.toDataURL("image/jpeg", 0.92),
      width: dims.width,
      height: dims.height,
    });
  }

  if (frames.length === 0) {
    throw new Error("No decodable frames found in TIFF.");
  }
  return frames;
}

async function decodeHeicToFrames(blob: Blob): Promise<RenderedCanvasFrame[]> {
  const heicModule = await import("heic2any");
  const heic2any = heicModule.default;
  const converted = await heic2any({
    blob,
    toType: "image/jpeg",
    quality: 0.92,
    multiple: true,
  });

  const blobs = Array.isArray(converted) ? converted : [converted];
  const frames: RenderedCanvasFrame[] = [];
  for (const b of blobs) {
    frames.push(await decodeStandardImageBlobToFrame(b));
  }
  return frames;
}

function buildPdfFromFrames(
  frames: RenderedCanvasFrame[],
  pdfName: string,
  ext: string
): ExtractedFile {
  const marginIn = 0.35;
  let doc: jsPDF | null = null;

  for (let idx = 0; idx < frames.length; idx += 1) {
    const frame = frames[idx];
    const isLandscape = frame.width > frame.height;
    const orientation: "portrait" | "landscape" = isLandscape ? "landscape" : "portrait";

    if (!doc) {
      doc = new jsPDF({
        unit: "in",
        format: "letter",
        orientation,
        compress: true,
      });
    } else {
      doc.addPage("letter", orientation);
    }

    const pageW = doc.internal.pageSize.getWidth();
    const pageH = doc.internal.pageSize.getHeight();
    const availW = pageW - marginIn * 2;
    const availH = pageH - marginIn * 2;

    const scale = Math.min(availW / frame.width, availH / frame.height);
    const drawW = frame.width * scale;
    const drawH = frame.height * scale;
    const drawX = (pageW - drawW) / 2;
    const drawY = (pageH - drawH) / 2;

    doc.addImage(frame.dataUrl, "JPEG", drawX, drawY, drawW, drawH, undefined, "FAST");
  }

  if (!doc) {
    throw new Error("No image pages rendered.");
  }

  const pdfBlob = doc.output("blob");
  return {
    id: generateItemId("pdf"),
    name: pdfName,
    mimeType: "application/pdf",
    size: pdfBlob.size,
    blob: pdfBlob,
    kind: "pdf",
    convertedFrom: ext.toUpperCase(),
  };
}

async function convertImageAttachmentToPdf(
  file: ExtractedFile,
  ext: string
): Promise<ExtractedFile> {
  let frames: RenderedCanvasFrame[];

  if (ext === "tif" || ext === "tiff") {
    const buffer = await file.blob.arrayBuffer();
    frames = await decodeTiffToFrames(buffer);
  } else if (ext === "heic" || ext === "heif") {
    frames = await decodeHeicToFrames(file.blob);
  } else {
    frames = [await decodeStandardImageBlobToFrame(file.blob)];
  }

  const pdfName = replaceFileExtension(file.name, "pdf");
  return buildPdfFromFrames(frames, pdfName, ext);
}

/**
 * Recursively processes attachments according to the user's Export Options.
 * Unchecked types keep their original format; failed/unsupported files safely fall back.
 */
export async function processAttachmentsWithOptions(
  attachments: ExtractedFile[],
  options: ConversionOptions,
  usedNames: Set<string>,
  onProgress?: (message: string) => void,
  depth = 0
): Promise<AttachmentProcessingResult> {
  const output: ExtractedFile[] = [];
  const fallbackNotes: string[] = [];

  for (const att of attachments) {
    const ext = getFileExtension(att.name);
    const lowerMime = (att.mimeType || "").toLowerCase();

    const isEmailAtt =
      EMAIL_EXTENSIONS.has(ext) ||
      lowerMime === "message/rfc822" ||
      lowerMime.includes("ms-outlook");
    const isWordAtt = WORD_EXTENSIONS.has(ext);
    const isExcelAtt = EXCEL_EXTENSIONS.has(ext);
    const isImageAtt = IMAGE_EXTENSIONS.has(ext) || lowerMime.startsWith("image/");

    // 1. Attached emails (.msg, .eml) -> PDF + recursive inner attachments
    if (isEmailAtt && options.convertAttachedEmailToPdf && depth < MAX_ATTACHED_EMAIL_DEPTH) {
      try {
        onProgress?.(`Converting attached email: ${att.name}...`);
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

        const innerPdf = await generateEmailPdf(
          parsedInner,
          innerPdfName,
          isMsg ? "MSG" : "EML"
        );
        output.push(innerPdf);

        if (parsedInner.attachments.length > 0) {
          const nested = await processAttachmentsWithOptions(
            parsedInner.attachments,
            options,
            usedNames,
            onProgress,
            depth + 1
          );
          output.push(...nested.files);
          fallbackNotes.push(...nested.fallbackNotes);
        }
        continue;
      } catch {
        // Safe fallback: keep original .msg / .eml file
        const safeName = deduplicateFileName(att.name, usedNames);
        fallbackNotes.push(`Kept original "${safeName}" (could not convert email).`);
        output.push({
          ...att,
          name: safeName,
          fallbackNote: "Kept original format",
        });
        continue;
      }
    }

    // 2. Attached Word docs (.docx, .rtf, .doc)
    if (isWordAtt && options.convertAttachedWordToPdf) {
      try {
        onProgress?.(`Converting Word doc: ${att.name}...`);
        const converted = await convertWordAttachmentToPdf(att, ext);
        converted.name = deduplicateFileName(converted.name, usedNames);
        output.push(converted);
        continue;
      } catch (err: unknown) {
        const safeName = deduplicateFileName(att.name, usedNames);
        const isLegacyDoc = err instanceof Error && err.message === "LEGACY_DOC";
        fallbackNotes.push(
          isLegacyDoc
            ? `Kept original "${safeName}" (legacy binary .doc requires desktop Word).`
            : `Kept original "${safeName}" (password-protected or unreadable Word doc).`
        );
        output.push({
          ...att,
          name: safeName,
          fallbackNote: isLegacyDoc
            ? "Legacy .doc kept as original"
            : "Kept original format",
        });
        continue;
      }
    }

    // 3. Attached Excel & CSV docs (.xlsx, .xls, .xlsm, .xlsb, .csv)
    if (isExcelAtt && options.convertAttachedExcelToPdf) {
      try {
        onProgress?.(`Converting Excel doc: ${att.name}...`);
        const converted = await convertExcelAttachmentToPdf(att, ext);
        converted.name = deduplicateFileName(converted.name, usedNames);
        output.push(converted);
        continue;
      } catch {
        const safeName = deduplicateFileName(att.name, usedNames);
        fallbackNotes.push(
          `Kept original "${safeName}" (password-protected or unreadable workbook).`
        );
        output.push({
          ...att,
          name: safeName,
          fallbackNote: "Kept original format",
        });
        continue;
      }
    }

    // 4. Attached Images (HEIC, JPG, PNG, GIF, TIF/TIFF, WebP, BMP)
    if (isImageAtt && options.convertAttachedImagesToPdf) {
      try {
        onProgress?.(`Converting image: ${att.name}...`);
        const converted = await convertImageAttachmentToPdf(att, ext || "img");
        converted.name = deduplicateFileName(converted.name, usedNames);
        output.push(converted);
        continue;
      } catch {
        const safeName = deduplicateFileName(att.name, usedNames);
        fallbackNotes.push(`Kept original "${safeName}" (could not decode image).`);
        output.push({
          ...att,
          name: safeName,
          fallbackNote: "Kept original format",
        });
        continue;
      }
    }

    // Default: keep original attachment untouched
    const safeName = deduplicateFileName(att.name, usedNames);
    output.push({
      ...att,
      name: safeName,
    });
  }

  return { files: output, fallbackNotes };
}
