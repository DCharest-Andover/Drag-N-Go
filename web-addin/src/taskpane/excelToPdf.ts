/*
 * High-fidelity, 100% local vector Excel / CSV -> PDF converter built on SheetJS + jsPDF.
 *
 * Why vector jsPDF instead of html2canvas:
 *  - Zero browser <canvas> height limit (never produces blank pages on long workbooks).
 *  - Produces crisp, selectable, searchable vector text and tiny file sizes.
 *  - Honors Excel hidden sheets, hidden rows/columns, merged cells (!merges),
 *    _xlnm.Print_Area, _xlnm.Print_Titles (repeating headers), and trims
 *    pre-numbered empty template rows (e.g. 5,000-row claim inventory templates).
 */

import { jsPDF } from "jspdf";
import type * as XLSXTypes from "xlsx";
import type { ExtractedFile } from "./types";
import { generateItemId, replaceFileExtension } from "./utils";

interface MergeSpan {
  sr: number;
  er: number;
  sc: number;
  ec: number;
}

interface SheetRange {
  s: { r: number; c: number };
  e: { r: number; c: number };
}

function formatCellValue(cell: XLSXTypes.CellObject | undefined): string {
  if (!cell) return "";
  if (typeof cell.w === "string") {
    return cell.w.trim();
  }
  if (cell.v === undefined || cell.v === null) {
    return "";
  }
  if (cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
    return cell.v.toLocaleDateString();
  }
  return String(cell.v).trim();
}

function isNumericCell(cell: XLSXTypes.CellObject | undefined): boolean {
  if (!cell) return false;
  if (cell.t === "n") return true;
  if (typeof cell.w === "string" && /^\$?-?\d[\d,]*(\.\d+)?%?$/.test(cell.w.trim())) {
    return true;
  }
  return false;
}

function isSheetHidden(
  workbook: XLSXTypes.WorkBook,
  sheetIndex: number
): boolean {
  const meta = workbook.Workbook?.Sheets?.[sheetIndex];
  return Boolean(meta && meta.Hidden);
}

function unquoteSheetName(raw: string): string {
  const trimmed = raw.trim();
  if (trimmed.startsWith("'") && trimmed.endsWith("'")) {
    return trimmed.slice(1, -1).replace(/''/g, "'");
  }
  return trimmed;
}

function parseSheetRangeRef(
  XLSX: typeof XLSXTypes,
  refText: string,
  expectedSheetName: string
): SheetRange | null {
  // Handle comma-separated multi-area refs by taking the bounding union for the matching sheet
  const parts = refText.split(",");
  let union: SheetRange | null = null;

  for (const part of parts) {
    const bangIdx = part.lastIndexOf("!");
    let addrPart = part.trim();
    if (bangIdx !== -1) {
      const sheetPart = unquoteSheetName(part.slice(0, bangIdx));
      if (sheetPart.toLowerCase() !== expectedSheetName.toLowerCase()) {
        continue;
      }
      addrPart = part.slice(bangIdx + 1).trim();
    }
    const cleanAddr = addrPart.replace(/\$/g, "");
    if (!cleanAddr || cleanAddr.includes("#REF")) continue;

    try {
      const decoded = XLSX.utils.decode_range(cleanAddr);
      if (
        !Number.isFinite(decoded.s.r) ||
        !Number.isFinite(decoded.e.r) ||
        !Number.isFinite(decoded.s.c) ||
        !Number.isFinite(decoded.e.c)
      ) {
        continue;
      }
      if (!union) {
        union = {
          s: { r: decoded.s.r, c: decoded.s.c },
          e: { r: decoded.e.r, c: decoded.e.c },
        };
      } else {
        union.s.r = Math.min(union.s.r, decoded.s.r);
        union.s.c = Math.min(union.s.c, decoded.s.c);
        union.e.r = Math.max(union.e.r, decoded.e.r);
        union.e.c = Math.max(union.e.c, decoded.e.c);
      }
    } catch {
      // Ignore non-cell-range formulas
    }
  }

  return union;
}

function getDefinedPrintArea(
  XLSX: typeof XLSXTypes,
  workbook: XLSXTypes.WorkBook,
  sheetName: string,
  sheetIndex: number
): SheetRange | null {
  const names = workbook.Workbook?.Names;
  if (!Array.isArray(names)) return null;

  for (const def of names) {
    if (!def?.Name || !def.Ref) continue;
    if (def.Name.toLowerCase() !== "_xlnm.print_area") continue;
    if (typeof def.Sheet === "number" && def.Sheet !== sheetIndex) continue;

    const parsed = parseSheetRangeRef(XLSX, def.Ref, sheetName);
    if (parsed) return parsed;
  }
  return null;
}

function getDefinedPrintTitleRows(
  workbook: XLSXTypes.WorkBook,
  sheetName: string,
  sheetIndex: number
): { startRow: number; endRow: number } | null {
  const names = workbook.Workbook?.Names;
  if (!Array.isArray(names)) return null;

  for (const def of names) {
    if (!def?.Name || !def.Ref) continue;
    if (def.Name.toLowerCase() !== "_xlnm.print_titles") continue;
    if (typeof def.Sheet === "number" && def.Sheet !== sheetIndex) continue;

    // Match row range like Inventory!$8:$8 or 'Sheet 1'!$1:$3
    const parts = def.Ref.split(",");
    for (const part of parts) {
      const bangIdx = part.lastIndexOf("!");
      let addrPart = part.trim();
      if (bangIdx !== -1) {
        const sheetPart = unquoteSheetName(part.slice(0, bangIdx));
        if (sheetPart.toLowerCase() !== sheetName.toLowerCase()) continue;
        addrPart = part.slice(bangIdx + 1).trim();
      }
      const match = addrPart.match(/^\$?(\d+):\$?(\d+)$/);
      if (match) {
        const r1 = parseInt(match[1], 10) - 1;
        const r2 = parseInt(match[2], 10) - 1;
        if (r1 >= 0 && r2 >= r1) {
          return { startRow: r1, endRow: r2 };
        }
      }
    }
  }

  return null;
}

/**
 * Computes the effective visible rows & columns for a worksheet, trimming:
 *  - hidden rows and hidden columns
 *  - completely empty trailing rows/columns (including blank formula results "")
 *  - trailing pre-numbered blank template rows (e.g. Col A = 2, 3, ... 5000 with nothing else)
 * while respecting _xlnm.Print_Area when present (and expanding if real data goes beyond it).
 */
function resolveEffectiveSheetBounds(
  XLSX: typeof XLSXTypes,
  workbook: XLSXTypes.WorkBook,
  sheet: XLSXTypes.WorkSheet,
  sheetName: string,
  sheetIndex: number
): { rows: number[]; cols: number[] } | null {
  const rawRef = sheet["!ref"];
  if (!rawRef) return null;

  const rawRange = XLSX.utils.decode_range(rawRef);
  const hiddenRowFlags = sheet["!rows"] || [];
  const hiddenColFlags = sheet["!cols"] || [];

  const isRowHidden = (r: number): boolean => Boolean(hiddenRowFlags[r]?.hidden);
  const isColHidden = (c: number): boolean => Boolean(hiddenColFlags[c]?.hidden);

  // Scan all non-empty cells in visible rows/columns
  const rowNonEmptyCols = new Map<number, Array<{ col: number; text: string }>>();
  let dataMinR = Infinity;
  let dataMaxR = -1;
  let dataMinC = Infinity;
  let dataMaxC = -1;

  for (const key of Object.keys(sheet)) {
    if (key.startsWith("!")) continue;
    const cell = sheet[key] as XLSXTypes.CellObject | undefined;
    const text = formatCellValue(cell);
    if (!text) continue;

    let addr: XLSXTypes.CellAddress;
    try {
      addr = XLSX.utils.decode_cell(key);
    } catch {
      continue;
    }

    if (isRowHidden(addr.r) || isColHidden(addr.c)) continue;

    if (addr.r < dataMinR) dataMinR = addr.r;
    if (addr.r > dataMaxR) dataMaxR = addr.r;
    if (addr.c < dataMinC) dataMinC = addr.c;
    if (addr.c > dataMaxC) dataMaxC = addr.c;

    let arr = rowNonEmptyCols.get(addr.r);
    if (!arr) {
      arr = [];
      rowNonEmptyCols.set(addr.r, arr);
    }
    arr.push({ col: addr.c, text });
  }

  if (dataMaxR < 0 || dataMaxC < 0) {
    return null;
  }

  // Detect last "substantive" row: ignore trailing rows that ONLY contain a single sequential
  // integer in column A (or first column), which is very common in pre-numbered Excel templates.
  const isSingleIntegerStubRow = (r: number): { col: number; num: number } | null => {
    const entries = rowNonEmptyCols.get(r);
    if (!entries || entries.length !== 1) return null;
    const only = entries[0];
    if (!/^\d{1,6}$/.test(only.text)) return null;
    return { col: only.col, num: parseInt(only.text, 10) };
  };

  let substantiveMaxR = dataMaxR;
  let trailingStubCount = 0;
  let prevStubNum: number | null = null;
  let prevStubCol: number | null = null;

  for (let r = dataMaxR; r >= dataMinR; r -= 1) {
    if (isRowHidden(r)) continue;
    const entries = rowNonEmptyCols.get(r);
    if (!entries || entries.length === 0) {
      continue;
    }
    const stub = isSingleIntegerStubRow(r);
    if (
      stub &&
      (prevStubCol === null || stub.col === prevStubCol) &&
      (prevStubNum === null || stub.num === prevStubNum - 1)
    ) {
      trailingStubCount += 1;
      prevStubCol = stub.col;
      prevStubNum = stub.num;
      substantiveMaxR = r - 1;
    } else {
      break;
    }
  }

  // Only strip trailing numbered stubs if there are at least 5 consecutive pre-numbered blank rows
  const effectiveDataMaxR = trailingStubCount >= 5 ? Math.max(dataMinR, substantiveMaxR) : dataMaxR;

  // Include merge extents for rows up to effectiveDataMaxR
  const merges = (sheet["!merges"] || []) as XLSXTypes.Range[];
  let mergedMaxR = effectiveDataMaxR;
  let mergedMaxC = dataMaxC;
  for (const m of merges) {
    if (m.s.r <= effectiveDataMaxR && m.s.r >= dataMinR) {
      if (m.e.r > mergedMaxR && m.e.r <= effectiveDataMaxR + 4) {
        mergedMaxR = m.e.r;
      }
      if (m.e.c > mergedMaxC && m.e.c <= rawRange.e.c) {
        mergedMaxC = m.e.c;
      }
    }
  }

  const printArea = getDefinedPrintArea(XLSX, workbook, sheetName, sheetIndex);

  let minR = dataMinR;
  let maxR = mergedMaxR;
  let minC = dataMinC;
  let maxC = mergedMaxC;

  if (printArea) {
    minR = Math.min(printArea.s.r, dataMinR);
    minC = Math.min(printArea.s.c, dataMinC);
    maxC = Math.max(printArea.e.c, mergedMaxC);
    // Keep within Print Area unless real filled rows extend past it; still strip empty stub tails!
    maxR =
      mergedMaxR > printArea.e.r
        ? mergedMaxR
        : Math.min(printArea.e.r, Math.max(mergedMaxR, printArea.s.r));
  }

  // Also ensure minR respects Print Area start when rows above Print Area are hidden or notes
  if (printArea && printArea.s.r > minR) {
    // Check if anything between minR and printArea.s.r is actually visible
    let hasVisibleAbove = false;
    for (let r = minR; r < printArea.s.r; r += 1) {
      if (!isRowHidden(r) && (rowNonEmptyCols.get(r)?.length || 0) > 0) {
        hasVisibleAbove = true;
        break;
      }
    }
    if (!hasVisibleAbove) {
      minR = printArea.s.r;
    }
  }

  // Collect visible non-empty columns within [minC..maxC]
  const cols: number[] = [];
  for (let c = minC; c <= maxC; c += 1) {
    if (!isColHidden(c)) {
      cols.push(c);
    }
  }

  // Collect visible rows within [minR..maxR] (skipping huge runs of >2 consecutive blank rows)
  const rows: number[] = [];
  let consecutiveBlank = 0;
  for (let r = minR; r <= maxR; r += 1) {
    if (isRowHidden(r)) continue;
    const hasContent = (rowNonEmptyCols.get(r)?.length || 0) > 0;
    const insideMerge = merges.some((m) => r >= m.s.r && r <= m.e.r && m.s.r >= minR && m.s.r <= maxR);

    if (hasContent || insideMerge) {
      rows.push(r);
      consecutiveBlank = 0;
    } else if (consecutiveBlank < 1) {
      rows.push(r);
      consecutiveBlank += 1;
    }
  }

  // Trim any trailing empty rows
  while (rows.length > 0) {
    const lastR = rows[rows.length - 1];
    const hasContent = (rowNonEmptyCols.get(lastR)?.length || 0) > 0;
    const insideMerge = merges.some((m) => lastR > m.s.r && lastR <= m.e.r && m.s.r >= minR);
    if (!hasContent && !insideMerge) {
      rows.pop();
    } else {
      break;
    }
  }

  if (rows.length === 0 || cols.length === 0) {
    return null;
  }

  return { rows, cols };
}

/**
 * Converts an Excel (.xlsx, .xls, .xlsm, .xlsb) or .csv attachment into a crisp,
 * multi-page vector PDF using SheetJS + jsPDF.
 */
export async function convertExcelAttachmentToVectorPdf(
  file: ExtractedFile,
  ext: string
): Promise<ExtractedFile> {
  const buffer = await file.blob.arrayBuffer();
  const XLSX = await import("xlsx");

  const workbook =
    ext === "csv"
      ? XLSX.read(new TextDecoder("utf-8", { fatal: false }).decode(buffer), {
          type: "string",
          cellDates: true,
        })
      : XLSX.read(buffer, { type: "array", cellDates: true });

  if (!workbook.SheetNames || workbook.SheetNames.length === 0) {
    throw new Error("Workbook has no worksheets.");
  }

  // Filter out hidden sheets unless every sheet is hidden
  const visibleSheetIndices = workbook.SheetNames.map((_, idx) => idx).filter(
    (idx) => !isSheetHidden(workbook, idx)
  );
  const targetIndices =
    visibleSheetIndices.length > 0
      ? visibleSheetIndices
      : workbook.SheetNames.map((_, idx) => idx);

  interface PreparedSheet {
    name: string;
    sheet: XLSXTypes.WorkSheet;
    rows: number[];
    cols: number[];
    merges: MergeSpan[];
    repeatRowIndices: number[];
  }

  const preparedSheets: PreparedSheet[] = [];

  for (const sheetIdx of targetIndices) {
    const sheetName = workbook.SheetNames[sheetIdx];
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) continue;

    const bounds = resolveEffectiveSheetBounds(
      XLSX,
      workbook,
      sheet,
      sheetName,
      sheetIdx
    );
    if (!bounds) continue;

    const { rows, cols } = bounds;
    const rowToLocal = new Map<number, number>();
    const colToLocal = new Map<number, number>();
    rows.forEach((r, i) => rowToLocal.set(r, i));
    cols.forEach((c, i) => colToLocal.set(c, i));

    // Map Excel merges into local visible row/col indices
    const localMerges: MergeSpan[] = [];
    for (const m of (sheet["!merges"] || []) as XLSXTypes.Range[]) {
      const sr = rowToLocal.get(m.s.r);
      const sc = colToLocal.get(m.s.c);
      if (sr === undefined || sc === undefined) continue;

      let er = sr;
      for (let r = m.s.r; r <= m.e.r; r += 1) {
        const lr = rowToLocal.get(r);
        if (lr !== undefined && lr > er) er = lr;
      }
      let ec = sc;
      for (let c = m.s.c; c <= m.e.c; c += 1) {
        const lc = colToLocal.get(c);
        if (lc !== undefined && lc > ec) ec = lc;
      }
      if (er > sr || ec > sc) {
        localMerges.push({ sr, er, sc, ec });
      }
    }

    // Detect repeating Print_Titles header rows
    const printTitles = getDefinedPrintTitleRows(workbook, sheetName, sheetIdx);
    const repeatRowIndices: number[] = [];
    if (printTitles) {
      for (let r = printTitles.startRow; r <= printTitles.endRow; r += 1) {
        const lr = rowToLocal.get(r);
        if (lr !== undefined) repeatRowIndices.push(lr);
      }
    }

    preparedSheets.push({
      name: sheetName,
      sheet,
      rows,
      cols,
      merges: localMerges,
      repeatRowIndices,
    });
  }

  if (preparedSheets.length === 0) {
    throw new Error("Workbook contains no visible cell data.");
  }

  let doc: jsPDF | null = null;
  const pageFooterInfo: Array<{ sheetName: string }> = [];

  for (const ps of preparedSheets) {
    const colCount = ps.cols.length;
    const orientation: "portrait" | "landscape" =
      colCount > 6 ? "landscape" : "portrait";

    if (!doc) {
      doc = new jsPDF({
        unit: "pt",
        format: "letter",
        orientation,
        compress: true,
      });
    } else {
      doc.addPage("letter", orientation);
    }
    pageFooterInfo.push({ sheetName: ps.name });

    const pageW = doc.internal.pageSize.getWidth();
    const pageH = doc.internal.pageSize.getHeight();
    const marginX = 28;
    const marginTop = 32;
    const marginBottom = 30;
    const usableW = pageW - marginX * 2;

    const fontSize = colCount > 12 ? 6.5 : colCount > 8 ? 7.5 : 8.5;
    const lineHeight = fontSize * 1.32;
    const cellPadX = 3.5;
    const cellPadY = 3.5;

    doc.setFont("helvetica", "normal");
    doc.setFontSize(fontSize);

    // Build fast merge lookup maps
    const mergeAnchor = new Map<string, MergeSpan>();
    const mergeCovered = new Set<string>();
    for (const m of ps.merges) {
      mergeAnchor.set(`${m.sr},${m.sc}`, m);
      for (let r = m.sr; r <= m.er; r += 1) {
        for (let c = m.sc; c <= m.ec; c += 1) {
          if (r !== m.sr || c !== m.sc) {
            mergeCovered.add(`${r},${c}`);
          }
        }
      }
    }

    // Read visible grid text + numeric alignment flags
    const gridText: string[][] = [];
    const gridNumeric: boolean[][] = [];
    const gridNonEmptyCounts: number[] = [];

    for (let lr = 0; lr < ps.rows.length; lr += 1) {
      const excelR = ps.rows[lr];
      const rowTexts: string[] = [];
      const rowNums: boolean[] = [];
      let nonEmpty = 0;
      for (let lc = 0; lc < ps.cols.length; lc += 1) {
        const excelC = ps.cols[lc];
        const cell = ps.sheet[XLSX.utils.encode_cell({ r: excelR, c: excelC })] as
          | XLSXTypes.CellObject
          | undefined;
        const txt = formatCellValue(cell);
        rowTexts.push(txt);
        rowNums.push(isNumericCell(cell));
        if (txt) nonEmpty += 1;
      }
      gridText.push(rowTexts);
      gridNumeric.push(rowNums);
      gridNonEmptyCounts.push(nonEmpty);
    }

    // Determine which rows should get subtle header styling (Print_Titles or first dense table header row)
    const headerRowSet = new Set<number>(ps.repeatRowIndices);
    if (headerRowSet.size === 0 && ps.rows.length > 0) {
      const maxColsPopulated = Math.max(...gridNonEmptyCounts);
      const firstDense = gridNonEmptyCounts.findIndex(
        (cnt) => cnt >= Math.max(2, Math.floor(maxColsPopulated * 0.6))
      );
      if (firstDense >= 0 && firstDense <= 12) {
        headerRowSet.add(firstDense);
      }
    }

    // Estimate natural column widths from non-merged cells (using actual header/body font weight)
    // and track the longest single unbroken token per column so short labels/codes never split mid-word.
    const rawColWeights = new Array<number>(colCount).fill(28);
    const minWordWidths = new Array<number>(colCount).fill(26);
    const sampleLimit = Math.min(ps.rows.length, 300);
    for (let lr = 0; lr < sampleLimit; lr += 1) {
      const isHeader = headerRowSet.has(lr);
      doc.setFont("helvetica", isHeader ? "bold" : "normal");
      for (let lc = 0; lc < colCount; lc += 1) {
        const key = `${lr},${lc}`;
        if (mergeCovered.has(key)) continue;
        const span = mergeAnchor.get(key);
        if (span && span.ec > span.sc) continue; // ignore multi-col merges for single-col width estimate
        const txt = gridText[lr][lc];
        if (!txt) continue;
        const measured = Math.min(200, doc.getTextWidth(txt) + cellPadX * 2 + 5);
        if (measured > rawColWeights[lc]) {
          rawColWeights[lc] = measured;
        }
        // Track longest single unbroken word (up to 85pt) to prevent ugly 1-char mid-word wraps
        const tokens = txt.split(/\s+/);
        for (const tok of tokens) {
          if (!tok) continue;
          const tokW = Math.min(85, doc.getTextWidth(tok) + cellPadX * 2 + 3);
          if (tokW > minWordWidths[lc]) {
            minWordWidths[lc] = tokW;
          }
        }
      }
    }
    doc.setFont("helvetica", "normal");

    const minWordTotal = minWordWidths.reduce((s, w) => s + w, 0);
    const colWidths = new Array<number>(colCount);
    if (minWordTotal <= usableW) {
      // Guarantee every column fits its longest word, then distribute remaining space proportionally
      const remaining = usableW - minWordTotal;
      const extras = rawColWeights.map((w, c) => Math.max(0, w - minWordWidths[c]));
      const extraSum = extras.reduce((s, v) => s + v, 0);
      for (let c = 0; c < colCount; c += 1) {
        const share = extraSum > 0 ? (extras[c] / extraSum) * remaining : remaining / colCount;
        colWidths[c] = minWordWidths[c] + share;
      }
    } else {
      const totalWeight = rawColWeights.reduce((sum, w) => sum + w, 0) || 1;
      const minColW = Math.min(34, usableW / Math.max(colCount, 1));
      const baseWidths = rawColWeights.map((w) =>
        Math.max(minColW, (w / totalWeight) * usableW)
      );
      const widthSum = baseWidths.reduce((s, w) => s + w, 0);
      const scaleFactor = usableW / widthSum;
      for (let c = 0; c < colCount; c += 1) {
        colWidths[c] = baseWidths[c] * scaleFactor;
      }
    }

    const colX: number[] = [];
    let accX = marginX;
    for (let c = 0; c < colWidths.length; c += 1) {
      colX.push(accX);
      accX += colWidths[c];
    }

    const getSpanWidth = (sc: number, ec: number): number => {
      let w = 0;
      for (let c = sc; c <= ec; c += 1) w += colWidths[c];
      return w;
    };

    // Precompute wrapped lines and row heights
    const cellLines = new Map<string, string[]>();
    const rowHeights = new Array<number>(ps.rows.length).fill(lineHeight + cellPadY * 2);

    for (let lr = 0; lr < ps.rows.length; lr += 1) {
      const isHeader = headerRowSet.has(lr);
      doc.setFont("helvetica", isHeader ? "bold" : "normal");
      let maxH = lineHeight + cellPadY * 2;

      for (let lc = 0; lc < colCount; lc += 1) {
        const key = `${lr},${lc}`;
        if (mergeCovered.has(key)) continue;
        const txt = gridText[lr][lc];
        if (!txt) continue;

        const span = mergeAnchor.get(key);
        const w = span ? getSpanWidth(span.sc, span.ec) : colWidths[lc];
        const innerW = Math.max(10, w - cellPadX * 2);
        const lines = doc.splitTextToSize(txt, innerW) as string[];
        cellLines.set(key, lines);

        const neededH = lines.length * lineHeight + cellPadY * 2;
        if (!span || span.er === span.sr) {
          if (neededH > maxH) maxH = neededH;
        }
      }
      rowHeights[lr] = Math.min(maxH, pageH - marginTop - marginBottom - 24);
    }

    // Ensure multi-row merges have enough combined height across their spanned rows
    for (const m of ps.merges) {
      if (m.er > m.sr) {
        const lines = cellLines.get(`${m.sr},${m.sc}`);
        if (!lines) continue;
        const neededH = lines.length * lineHeight + cellPadY * 2;
        let combinedH = 0;
        for (let r = m.sr; r <= m.er; r += 1) combinedH += rowHeights[r];
        if (neededH > combinedH) {
          rowHeights[m.er] += neededH - combinedH;
        }
      }
    }

    // Draw sheet title banner on first page of this sheet
    let cursorY = marginTop;
    const showBanner = preparedSheets.length > 1 || ext !== "csv";
    if (showBanner) {
      doc.setFont("helvetica", "bold");
      doc.setFontSize(11);
      doc.setTextColor(11, 79, 138);
      const bannerTitle =
        preparedSheets.length > 1
          ? `${file.name}  —  ${ps.name}`
          : `${ps.name}`;
      doc.text(bannerTitle, marginX, cursorY);
      cursorY += 6;
      doc.setDrawColor(0, 120, 212);
      doc.setLineWidth(1.0);
      doc.line(marginX, cursorY, marginX + usableW, cursorY);
      cursorY += 10;
    }

    const drawRow = (lr: number, yTop: number): void => {
      if (!doc) return;
      const isHeader = headerRowSet.has(lr);
      const h = rowHeights[lr];

      for (let lc = 0; lc < colCount; lc += 1) {
        const key = `${lr},${lc}`;
        if (mergeCovered.has(key)) continue;

        const span = mergeAnchor.get(key);
        const w = span ? getSpanWidth(span.sc, span.ec) : colWidths[lc];
        let boxH = h;
        if (span && span.er > span.sr) {
          boxH = 0;
          for (let r = span.sr; r <= span.er; r += 1) boxH += rowHeights[r];
        }

        const x = colX[lc];

        // Fill background for header rows
        if (isHeader) {
          doc.setFillColor(237, 243, 250);
          doc.rect(x, yTop, w, boxH, "F");
        }

        // Subtle grid border
        doc.setDrawColor(205, 212, 220);
        doc.setLineWidth(0.45);
        doc.rect(x, yTop, w, boxH, "S");

        // Cell text
        const lines = cellLines.get(key);
        if (lines && lines.length > 0) {
          doc.setFont("helvetica", isHeader ? "bold" : "normal");
          doc.setFontSize(fontSize);
          doc.setTextColor(20, 24, 28);

          const alignRight = !isHeader && !span && gridNumeric[lr][lc];
          let textY = yTop + cellPadY + fontSize * 0.85;
          for (const line of lines) {
            if (textY > yTop + boxH - 1.5) break;
            if (alignRight) {
              doc.text(line, x + w - cellPadX, textY, { align: "right" });
            } else {
              doc.text(line, x + cellPadX, textY);
            }
            textY += lineHeight;
          }
        }
      }
    };

    const maxPageY = pageH - marginBottom;

    // Render all rows, keeping vertical merges together on the same page
    let lr = 0;
    while (lr < ps.rows.length) {
      // Check if this row starts any multi-row merge so we keep the whole block together
      let blockEndR = lr;
      for (const m of ps.merges) {
        if (m.sr >= lr && m.sr <= blockEndR && m.er > blockEndR) {
          blockEndR = m.er;
        }
      }

      let blockH = 0;
      for (let r = lr; r <= blockEndR; r += 1) blockH += rowHeights[r];

      if (cursorY + blockH > maxPageY && cursorY > marginTop + 20) {
        doc.addPage("letter", orientation);
        pageFooterInfo.push({ sheetName: ps.name });
        cursorY = marginTop;

        // Repeat Print_Titles header rows at top of continuation page
        for (const repR of ps.repeatRowIndices) {
          if (repR < lr) {
            drawRow(repR, cursorY);
            cursorY += rowHeights[repR];
          }
        }
      }

      for (let r = lr; r <= blockEndR; r += 1) {
        drawRow(r, cursorY);
        cursorY += rowHeights[r];
      }

      lr = blockEndR + 1;
    }
  }

  if (!doc) {
    throw new Error("No spreadsheet pages rendered.");
  }

  // Add subtle page footer to every page
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    const pw = doc.internal.pageSize.getWidth();
    const ph = doc.internal.pageSize.getHeight();
    doc.setFont("helvetica", "normal");
    doc.setFontSize(7.5);
    doc.setTextColor(110, 119, 129);
    const sheetLabel = pageFooterInfo[p - 1]?.sheetName || "";
    const leftText = sheetLabel ? `${file.name}  •  ${sheetLabel}` : file.name;
    doc.text(leftText, 28, ph - 14);
    doc.text(`Page ${p} of ${totalPages}`, pw - 28, ph - 14, { align: "right" });
  }

  const pdfName = replaceFileExtension(file.name, "pdf");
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
