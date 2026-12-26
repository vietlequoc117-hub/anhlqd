import ExcelJS from "exceljs";
import JSZip from "jszip";
import * as XLSX from "xlsx";
import {
  ExcelSheetData,
  ExcelHeaderCol,
  ExcelStudentRow,
  normalizeSbdClient,
  canonicalSbdKey,
  unpaddedNumericKey,
  resolvePhachInMap,
  parseVietnameseScoreClient,
} from "./sampleGradingSheet";

export function colNumberToLetter(col: number): string {
  let temp = 0;
  let letter = "";
  let c = col;
  while (c > 0) {
    temp = (c - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    c = (c - temp - 1) / 26;
  }
  return letter;
}

export function colLetterToNumber(letter: string): number {
  const clean = letter.trim().toUpperCase();
  let col = 0;
  for (let i = 0; i < clean.length; i++) {
    col = col * 26 + (clean.charCodeAt(i) - 64);
  }
  return col;
}

function stripVietnameseDiacritics(input: string): string {
  return input
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .replace(/Đ/g, "D")
    .toLowerCase();
}

export function extractCellValue(cellValue: ExcelJS.CellValue): string | number | null {
  if (cellValue === null || cellValue === undefined) return null;
  if (typeof cellValue === "number" || typeof cellValue === "string") {
    return cellValue;
  }
  if (typeof cellValue === "boolean") {
    return cellValue ? "TRUE" : "FALSE";
  }
  if (cellValue instanceof Date) {
    const d = String(cellValue.getDate()).padStart(2, "0");
    const m = String(cellValue.getMonth() + 1).padStart(2, "0");
    const y = cellValue.getFullYear();
    return `${d}/${m}/${y}`;
  }
  if (typeof cellValue === "object") {
    if ("richText" in cellValue && Array.isArray(cellValue.richText)) {
      return cellValue.richText.map((rt) => rt.text).join("");
    }
    if ("result" in cellValue) {
      if (cellValue.result === null || cellValue.result === undefined) {
        return null;
      }
      if (typeof cellValue.result === "object" && "error" in cellValue.result) {
        return null;
      }
      return extractCellValue(cellValue.result as ExcelJS.CellValue);
    }
    if ("error" in cellValue) {
      return null;
    }
    if ("text" in cellValue && typeof cellValue.text === "string") {
      return cellValue.text;
    }
    if ("formula" in cellValue || "sharedFormula" in cellValue) {
      return null;
    }
  }
  const str = String(cellValue);
  return str === "[object Object]" ? null : str;
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const clean = base64.includes(",") ? base64.split(",")[1] : base64;
  const binaryString = atob(clean);
  const len = binaryString.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = binaryString.charCodeAt(i);
  }
  return bytes.buffer;
}

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let binary = "";
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode.apply(
      null,
      Array.from(bytes.subarray(i, i + chunkSize))
    );
  }
  return btoa(binary);
}

/**
 * Checks whether an ExcelJS workbook actually contains populated cells across its worksheets.
 */
function workbookHasPopulatedCells(wb: ExcelJS.Workbook): boolean {
  if (!wb.worksheets || wb.worksheets.length === 0) return false;
  for (const ws of wb.worksheets) {
    let populated = 0;
    ws.eachRow({ includeEmpty: false }, (row) => {
      if (populated >= 3) return;
      row.eachCell({ includeEmpty: false }, (cell) => {
        const v = extractCellValue(cell.value);
        if (v !== null && String(v).trim() !== "") {
          populated++;
        }
      });
    });
    if (populated >= 2) return true;
  }
  return false;
}

/**
 * Repairs non-standard `.xlsx` ZIP/XML archives (commonly exported by VNEDU, SMAS, ClosedXML,
 * OpenXML SDK, DevExpress, Strict OpenXML, WPS) while preserving 100% of original styles,
 * borders, fonts, and merged cells so ExcelJS can parse and write them losslessly.
 */
async function normalizeQuirkyXlsxZip(arrayBuffer: ArrayBuffer): Promise<ArrayBuffer | null> {
  try {
    const bytes = new Uint8Array(arrayBuffer);
    // Must start with ZIP magic bytes "PK"
    if (bytes.length < 4 || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      return null;
    }

    const srcZip = await JSZip.loadAsync(arrayBuffer);
    const outZip = new JSZip();

    // Track renamed worksheet paths (e.g. xl/worksheets/Sheet1.xml or xl/worksheets/BangDiem.xml -> xl/worksheets/sheet1.xml)
    const sheetRenameMap = new Map<string, string>();
    let nextSheetIdx = 1;

    const allEntries = Object.values(srcZip.files).filter((f) => !f.dir);

    for (const entry of allEntries) {
      const cleanName = entry.name.replace(/^\/+/, "").replace(/\\/g, "/");
      const lower = cleanName.toLowerCase();
      if (
        lower.startsWith("xl/worksheets/") &&
        lower.endsWith(".xml") &&
        !lower.includes("/_rels/")
      ) {
        const standardMatch = cleanName.match(/^xl\/worksheets\/sheet(\d+)\.xml$/);
        if (standardMatch) {
          sheetRenameMap.set(cleanName, cleanName);
          nextSheetIdx = Math.max(nextSheetIdx, parseInt(standardMatch[1], 10) + 1);
        } else {
          const targetName = `xl/worksheets/sheet${nextSheetIdx++}.xml`;
          sheetRenameMap.set(cleanName, targetName);
        }
      }
    }

    const normalizeXmlText = (xml: string): string => {
      return (
        xml
          // Convert Strict OpenXML namespaces to Transitional OOXML supported by ExcelJS
          .replace(
            /http:\/\/purl\.oclc\.org\/ooxml\/spreadsheetml\/main/g,
            "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
          )
          .replace(
            /http:\/\/purl\.oclc\.org\/ooxml\/officeDocument\/relationships/g,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
          )
          // Strip common XML namespace prefixes (e.g. <x:worksheet>, <x:row>, <x:c>, <x:v>, <x:si>, <x:t>)
          .replace(
            /<(\/?)(?:x|ss|sml|main):([A-Za-z_][\w.-]*)/g,
            "<$1$2"
          )
          .replace(
            /\bxmlns:(?:x|ss|sml|main)=("http:\/\/schemas\.openxmlformats\.org\/spreadsheetml\/2006\/main")/g,
            "xmlns=$1"
          )
      );
    };

    for (const entry of allEntries) {
      let cleanName = entry.name.replace(/^\/+/, "").replace(/\\/g, "/");
      const lower = cleanName.toLowerCase();

      if (lower === "xl/workbook.xml") cleanName = "xl/workbook.xml";
      else if (lower === "xl/_rels/workbook.xml.rels") cleanName = "xl/_rels/workbook.xml.rels";
      else if (lower === "xl/sharedstrings.xml") cleanName = "xl/sharedStrings.xml";
      else if (lower === "xl/styles.xml") cleanName = "xl/styles.xml";
      else if (lower === "_rels/.rels") cleanName = "_rels/.rels";
      else if (sheetRenameMap.has(cleanName)) {
        cleanName = sheetRenameMap.get(cleanName)!;
      } else if (lower.startsWith("xl/worksheets/_rels/") && lower.endsWith(".xml.rels")) {
        const baseXml = cleanName
          .replace(/\/_rels\//i, "/")
          .replace(/\.rels$/i, "");
        const matchedOrigin = Array.from(sheetRenameMap.keys()).find(
          (k) => k.toLowerCase() === baseXml.toLowerCase()
        );
        if (matchedOrigin) {
          const mapped = sheetRenameMap.get(matchedOrigin)!;
          const sheetFile = mapped.split("/").pop()!;
          cleanName = `xl/worksheets/_rels/${sheetFile}.rels`;
        }
      }

      if (lower.endsWith(".xml") || lower.endsWith(".rels")) {
        let text = await entry.async("string");
        text = normalizeXmlText(text);

        if (cleanName === "xl/_rels/workbook.xml.rels") {
          // Rewrite Target paths so they match normalized xl/worksheets/sheetN.xml and xl/sharedStrings.xml
          text = text.replace(/Target="([^"]+)"/g, (_m, rawTarget: string) => {
            let t = rawTarget.replace(/\\/g, "/").replace(/^\/+/, "");
            if (t.toLowerCase().startsWith("xl/")) {
              t = t.slice(3);
            }
            const fullPath = `xl/${t}`;
            const foundKey = Array.from(sheetRenameMap.keys()).find(
              (k) => k.toLowerCase() === fullPath.toLowerCase()
            );
            if (foundKey) {
              const mapped = sheetRenameMap.get(foundKey)!;
              return `Target="${mapped.replace(/^xl\//, "")}"`;
            }
            if (t.toLowerCase() === "sharedstrings.xml") {
              return `Target="sharedStrings.xml"`;
            }
            if (t.toLowerCase() === "styles.xml") {
              return `Target="styles.xml"`;
            }
            return `Target="${t}"`;
          });
        }

        outZip.file(cleanName, text);
      } else {
        const bin = await entry.async("uint8array");
        outZip.file(cleanName, bin);
      }
    }

    return await outZip.generateAsync({ type: "arraybuffer" });
  } catch {
    return null;
  }
}

/**
 * Universal fallback using SheetJS (`xlsx`) for `.xls` (Excel 97-2003), HTML-as-Excel,
 * SpreadsheetML 2003, or heavily non-standard `.xlsx` files that ExcelJS cannot read directly.
 * Rebuilds a clean ExcelJS workbook preserving all values, merges, and column widths.
 */
async function convertViaSheetJsToExcelJs(
  arrayBuffer: ArrayBuffer
): Promise<{ workbook: ExcelJS.Workbook; normalizedFileBase64: string }> {
  const sjsWb = XLSX.read(new Uint8Array(arrayBuffer), {
    type: "array",
    cellDates: true,
    cellNF: true,
  });

  if (!sjsWb.SheetNames || sjsWb.SheetNames.length === 0) {
    throw new Error("File Excel không có trang tính (worksheet) nào.");
  }

  const wb = new ExcelJS.Workbook();

  for (const sheetName of sjsWb.SheetNames) {
    const sjsWs = sjsWb.Sheets[sheetName];
    if (!sjsWs) continue;

    const ws = wb.addWorksheet(sheetName.slice(0, 31) || "Sheet1", {
      views: [{ showGridLines: true }],
    });

    const ref = sjsWs["!ref"];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      for (let r = range.s.r; r <= range.e.r; r++) {
        const excelRow = ws.getRow(r + 1);
        for (let c = range.s.c; c <= range.e.c; c++) {
          const addr = XLSX.utils.encode_cell({ r, c });
          const cellObj = sjsWs[addr];
          if (!cellObj || cellObj.v === undefined || cellObj.v === null) continue;

          const targetCell = excelRow.getCell(c + 1);
          if (cellObj.t === "n") {
            targetCell.value = Number(cellObj.v);
          } else if (cellObj.t === "d" && cellObj.v instanceof Date) {
            const d = String(cellObj.v.getDate()).padStart(2, "0");
            const m = String(cellObj.v.getMonth() + 1).padStart(2, "0");
            const y = cellObj.v.getFullYear();
            targetCell.value = `${d}/${m}/${y}`;
          } else {
            targetCell.value = String(cellObj.w ?? cellObj.v);
          }
          targetCell.font = { name: "Times New Roman", size: 11 };
        }
      }
    }

    if (Array.isArray(sjsWs["!cols"])) {
      sjsWs["!cols"].forEach((colInfo, idx) => {
        if (colInfo && typeof colInfo.wch === "number") {
          ws.getColumn(idx + 1).width = Math.max(6, colInfo.wch + 2);
        }
      });
    }

    if (Array.isArray(sjsWs["!merges"])) {
      for (const merge of sjsWs["!merges"]) {
        try {
          ws.mergeCells(
            merge.s.r + 1,
            merge.s.c + 1,
            merge.e.r + 1,
            merge.e.c + 1
          );
        } catch {
          // Ignore overlapping merge definitions
        }
      }
    }
  }

  const rebuiltBuf = await wb.xlsx.writeBuffer();
  return {
    workbook: wb,
    normalizedFileBase64: arrayBufferToBase64(rebuiltBuf),
  };
}

/**
 * 3-Tier Resilient Excel Loader:
 * 1. Direct ExcelJS load (100% lossless formatting)
 * 2. In-memory ZIP/XML normalization + ExcelJS load (100% lossless formatting on VNEDU/SMAS/Strict OOXML)
 * 3. SheetJS universal conversion fallback (.xls / HTML-Excel / XML 2003 / edge-case .xlsx)
 */
async function loadExcelWorkbookResilient(fileBase64: string): Promise<{
  workbook: ExcelJS.Workbook;
  normalizedFileBase64: string;
}> {
  const arrayBuffer = base64ToArrayBuffer(fileBase64);

  // Tier 1: Direct ExcelJS load
  try {
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(arrayBuffer);
    if (workbookHasPopulatedCells(wb)) {
      return { workbook: wb, normalizedFileBase64: fileBase64 };
    }
  } catch {
    // Proceed to Tier 2
  }

  // Tier 2: Normalize quirky .xlsx ZIP/XML and reload with ExcelJS (preserves all formatting)
  const normalizedBuf = await normalizeQuirkyXlsxZip(arrayBuffer);
  if (normalizedBuf) {
    try {
      const wbNorm = new ExcelJS.Workbook();
      await wbNorm.xlsx.load(normalizedBuf);
      if (workbookHasPopulatedCells(wbNorm)) {
        return {
          workbook: wbNorm,
          normalizedFileBase64: arrayBufferToBase64(normalizedBuf),
        };
      }
    } catch {
      // Proceed to Tier 3
    }
  }

  // Tier 3: Universal SheetJS fallback (handles .xls, HTML-as-Excel, Strict OOXML, etc.)
  return await convertViaSheetJsToExcelJs(arrayBuffer);
}

function getWorksheetActualBounds(worksheet: ExcelJS.Worksheet): {
  maxRow: number;
  maxCol: number;
} {
  let maxRow = worksheet.rowCount || 0;
  let maxCol = worksheet.columnCount || 0;
  worksheet.eachRow({ includeEmpty: false }, (row, rowNumber) => {
    if (rowNumber > maxRow) maxRow = rowNumber;
    row.eachCell({ includeEmpty: false }, (_cell, colNumber) => {
      if (colNumber > maxCol) maxCol = colNumber;
    });
  });
  return { maxRow, maxCol: Math.max(maxCol, 6) };
}

function detectSheetColumns(worksheet: ExcelJS.Worksheet): {
  headerRow: number;
  sbdCol: string;
  phachCol: string;
  scoreCol: string;
  hasExplicitSbdHeader: boolean;
  hasExplicitPhachHeader: boolean;
  hasExplicitScoreHeader: boolean;
} {
  const { maxRow, maxCol } = getWorksheetActualBounds(worksheet);
  let detectedHeaderRow = 6;
  let detectedSbdCol = "G";
  let detectedPhachCol = "";
  let detectedScoreCol = "I";
  let hasExplicitSbdHeader = false;
  let hasExplicitPhachHeader = false;
  let hasExplicitScoreHeader = false;
  let bestScore = -1;

  const scanLimit = Math.min(30, maxRow);
  for (let r = 1; r <= scanLimit; r++) {
    const row = worksheet.getRow(r);
    let foundSbd = "";
    let foundPhach = "";
    let foundScore = "";
    let foundStt = false;
    let foundName = false;

    row.eachCell({ includeEmpty: false }, (cell, colNumber) => {
      const rawText = String(extractCellValue(cell.value) ?? "")
        .normalize("NFC")
        .replace(/[\r\n]+/g, " ")
        .replace(/\s+/g, " ")
        .trim();

      // Skip long title/banner cells (e.g. "BẢNG ĐIỂM THI MÔN: VĂN 8")
      if (!rawText || rawText.length > 40) return;

      const text = rawText.toLowerCase();
      const ascii = stripVietnameseDiacritics(rawText);

      if (ascii === "stt" || ascii === "st t" || ascii === "tt") {
        foundStt = true;
      }
      if (
        ascii.includes("ho va ten") ||
        ascii === "ho ten" ||
        ascii.includes("ten thi sinh") ||
        ascii.includes("ten hoc sinh")
      ) {
        foundName = true;
      }
      if (
        ascii === "sbd" ||
        ascii === "s.b.d" ||
        ascii === "so bd" ||
        ascii === "so b.d" ||
        ascii.includes("so bao danh") ||
        ascii === "ma sbd" ||
        ascii === "so danh" ||
        ascii === "ma thi sinh" ||
        ascii === "ma ts"
      ) {
        foundSbd = colNumberToLetter(colNumber);
      }
      if (
        ascii.includes("ma phach") ||
        ascii === "phach" ||
        ascii.includes("so phach")
      ) {
        foundPhach = colNumberToLetter(colNumber);
      }
      if (
        ascii === "diem" ||
        ascii === "diem so" ||
        ascii === "diem thi" ||
        ascii === "diem tong" ||
        ascii === "tong diem" ||
        ascii.includes("diem bang so") ||
        text === "điểm"
      ) {
        foundScore = colNumberToLetter(colNumber);
      }
    });

    const rowRank =
      (foundSbd ? 4 : 0) +
      (foundPhach ? 4 : 0) +
      (foundScore ? 3 : 0) +
      (foundName ? 2 : 0) +
      (foundStt ? 1 : 0);

    if (rowRank > bestScore && (foundSbd || foundPhach || foundScore || (foundStt && foundName))) {
      bestScore = rowRank;
      detectedHeaderRow = r;
      if (foundSbd) {
        detectedSbdCol = foundSbd;
        hasExplicitSbdHeader = true;
      }
      detectedPhachCol = foundPhach;
      hasExplicitPhachHeader = Boolean(foundPhach);
      if (foundScore) {
        detectedScoreCol = foundScore;
        hasExplicitScoreHeader = true;
      }
      if (foundSbd && (foundPhach || foundScore)) {
        break;
      }
    }
  }

  // If the detected header cell is vertically merged down into the next row, advance headerRow to the bottom of the merge
  if (hasExplicitSbdHeader && detectedHeaderRow < maxRow) {
    const sbdColNum = colLetterToNumber(detectedSbdCol);
    const curCell = worksheet.getRow(detectedHeaderRow).getCell(sbdColNum);
    const nextCell = worksheet.getRow(detectedHeaderRow + 1).getCell(sbdColNum);
    if (
      curCell.isMerged &&
      nextCell.isMerged &&
      curCell.master &&
      nextCell.master &&
      curCell.master.address === nextCell.master.address
    ) {
      detectedHeaderRow = detectedHeaderRow + 1;
    }
  }

  // Data-pattern fallback: if SBD header text wasn't matched, infer SBD column from cell values (e.g. 80001, K9.001)
  if (!hasExplicitSbdHeader && maxRow > detectedHeaderRow) {
    let bestCol = 0;
    let bestHits = 0;
    const sampleEnd = Math.min(maxRow, detectedHeaderRow + 25);

    for (let c = 2; c <= maxCol; c++) {
      let hits = 0;
      for (let r = detectedHeaderRow + 1; r <= sampleEnd; r++) {
        const val = extractCellValue(worksheet.getRow(r).getCell(c).value);
        if (val === null) continue;
        const norm = normalizeSbdClient(val);
        // Match 4-8 digit pure SBDs (e.g. 80001) or alphanumeric SBDs (e.g. K9.001, A123) while excluding dates (dd/mm/yyyy)
        if (
          !String(val).includes("/") &&
          (/^\d{4,8}$/.test(norm) || /^[A-Z]{1,3}\d\.?\d{2,5}$/.test(norm))
        ) {
          hits++;
        }
      }
      if (hits > bestHits) {
        bestHits = hits;
        bestCol = c;
      }
    }
    if (bestCol > 0 && bestHits >= 2) {
      detectedSbdCol = colNumberToLetter(bestCol);
    }
  }

  return {
    headerRow: detectedHeaderRow,
    sbdCol: detectedSbdCol,
    phachCol: detectedPhachCol,
    scoreCol: detectedScoreCol,
    hasExplicitSbdHeader,
    hasExplicitPhachHeader,
    hasExplicitScoreHeader,
  };
}

function isRepeatedHeaderRow(sbdStr: string, phachStr: string): boolean {
  const sAscii = stripVietnameseDiacritics(sbdStr.trim());
  const pAscii = stripVietnameseDiacritics(phachStr.trim());
  return (
    sAscii === "sbd" ||
    sAscii === "s.b.d" ||
    sAscii === "so bd" ||
    sAscii === "so bao danh" ||
    pAscii === "ma phach" ||
    pAscii === "phach"
  );
}

/**
 * Counts how many real student/data rows exist on a worksheet after its detected header row.
 */
function countWorksheetStudentRows(
  worksheet: ExcelJS.Worksheet,
  cols: ReturnType<typeof detectSheetColumns>
): number {
  const { maxRow } = getWorksheetActualBounds(worksheet);
  if (maxRow <= cols.headerRow) return 0;

  const sbdColNum = colLetterToNumber(cols.sbdCol);
  const phachColNum = cols.phachCol ? colLetterToNumber(cols.phachCol) : 0;
  let count = 0;

  for (let r = cols.headerRow + 1; r <= maxRow; r++) {
    const row = worksheet.getRow(r);
    const sbdRaw = extractCellValue(row.getCell(sbdColNum).value);
    const sbdStr = sbdRaw !== null ? String(sbdRaw).trim() : "";
    const phachRaw =
      phachColNum > 0 ? extractCellValue(row.getCell(phachColNum).value) : null;
    const phachStr = phachRaw !== null ? String(phachRaw).trim() : "";
    if (isRepeatedHeaderRow(sbdStr, phachStr)) continue;
    if (sbdStr || phachStr) {
      count++;
    }
  }
  return count;
}

/**
 * Automatically classifies whether a loaded Excel file is:
 * - "PHACH_MAP" (Bảng ghép SBD <-> MÃ PHÁCH, has a MÃ PHÁCH column)
 * - "ROSTER_SBD" (Bảng điểm thí sinh chính thức có Họ và tên, Ngày sinh, SBD, Điểm)
 */
export function detectExcelFileRole(
  data: ExcelSheetData
): "ROSTER_SBD" | "PHACH_MAP" {
  if (data.detectedPhachCol) {
    return "PHACH_MAP";
  }
  const hasPhachHeader = data.headers.some((h) => {
    const lbl = stripVietnameseDiacritics(h.label);
    return lbl.includes("phach");
  });
  return hasPhachHeader ? "PHACH_MAP" : "ROSTER_SBD";
}

/**
 * 100% Client-Side Excel Inspector (Runs directly in browser on Vercel / GitHub Pages without backend API)
 * Supports both Bảng điểm SBD and Bảng ghép SBD <-> MÃ PHÁCH across `.xlsx`, quirky OOXML, and `.xls`.
 */
export async function parseExcelClientSide(params: {
  fileBase64: string;
  fileName: string;
  preferredHeaderRow?: number;
  preferredSbdCol?: string;
  preferredPhachCol?: string;
  preferredScoreCol?: string;
  targetSheetIndex?: number;
}): Promise<ExcelSheetData> {
  const {
    fileBase64,
    fileName,
    preferredHeaderRow,
    preferredSbdCol,
    preferredPhachCol,
    preferredScoreCol,
    targetSheetIndex,
  } = params;

  const { workbook, normalizedFileBase64 } = await loadExcelWorkbookResilient(fileBase64);

  if (!workbook.worksheets || workbook.worksheets.length === 0) {
    throw new Error("File Excel không có trang tính (worksheet) nào.");
  }

  const availableSheets = workbook.worksheets.map((ws, idx) => {
    const bounds = getWorksheetActualBounds(ws);
    return {
      index: idx,
      name: ws.name,
      rowCount: bounds.maxRow,
    };
  });

  // If caller did not specify a sheet index, automatically choose the best visible worksheet with student rows!
  let sheetIdx = 0;
  if (
    typeof targetSheetIndex === "number" &&
    targetSheetIndex >= 0 &&
    targetSheetIndex < workbook.worksheets.length
  ) {
    sheetIdx = targetSheetIndex;
  } else {
    let bestRank = -1;
    for (let idx = 0; idx < workbook.worksheets.length; idx++) {
      const ws = workbook.worksheets[idx];
      const cols = detectSheetColumns(ws);
      const studentCount = countWorksheetStudentRows(ws, cols);
      const isVisible = ws.state !== "hidden" && ws.state !== "veryHidden";
      const rank =
        (isVisible ? 100000 : 0) +
        (cols.hasExplicitSbdHeader ? 10000 : 0) +
        (cols.hasExplicitScoreHeader || cols.hasExplicitPhachHeader ? 2000 : 0) +
        studentCount;
      if (studentCount > 0 && rank > bestRank) {
        bestRank = rank;
        sheetIdx = idx;
      } else if (bestRank < 0 && isVisible && availableSheets[idx].rowCount > 0) {
        sheetIdx = idx;
      }
    }
  }

  const worksheet = workbook.worksheets[sheetIdx] || workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("File Excel không có trang tính (worksheet) nào.");
  }

  const { maxRow, maxCol: boundsMaxCol } = getWorksheetActualBounds(worksheet);
  const autoDetected = detectSheetColumns(worksheet);
  const detectedHeaderRow = preferredHeaderRow || autoDetected.headerRow;
  const detectedSbdCol = preferredSbdCol || autoDetected.sbdCol;
  const detectedPhachCol =
    preferredPhachCol !== undefined ? preferredPhachCol : autoDetected.phachCol;
  const detectedScoreCol = preferredScoreCol || autoDetected.scoreCol;

  const titleRows: Array<{ rowNumber: number; texts: string[] }> = [];
  for (let r = 1; r < detectedHeaderRow; r++) {
    const row = worksheet.getRow(r);
    const seenTexts = new Set<string>();
    row.eachCell({ includeEmpty: false }, (cell) => {
      const val = String(extractCellValue(cell.value) ?? "").trim();
      if (val && !seenTexts.has(val)) {
        seenTexts.add(val);
      }
    });
    if (seenTexts.size > 0) {
      titleRows.push({ rowNumber: r, texts: Array.from(seenTexts) });
    }
  }

  const sbdColNum = colLetterToNumber(detectedSbdCol);
  const phachColNum = detectedPhachCol ? colLetterToNumber(detectedPhachCol) : 0;
  const scoreColNum = colLetterToNumber(detectedScoreCol);

  const headerRowObj = worksheet.getRow(detectedHeaderRow);
  const maxCol = Math.max(boundsMaxCol, sbdColNum, phachColNum, scoreColNum, 6);
  const headers: ExcelHeaderCol[] = [];

  for (let c = 1; c <= maxCol; c++) {
    const colLetter = colNumberToLetter(c);
    const rawLabel = String(extractCellValue(headerRowObj.getCell(c).value) ?? "")
      .normalize("NFC")
      .replace(/[\r\n]+/g, " ")
      .replace(/\s+/g, " ")
      .trim();
    const label = rawLabel === "ST T" ? "STT" : rawLabel;
    const colWidth = worksheet.getColumn(c).width || 12;
    if (label || c <= boundsMaxCol || c === sbdColNum || c === scoreColNum || c === phachColNum) {
      headers.push({
        colLetter,
        colNumber: c,
        label: label || `Cột ${colLetter}`,
        width: Math.round(colWidth * 10) / 10,
      });
    }
  }

  const studentRows: ExcelStudentRow[] = [];

  for (let r = detectedHeaderRow + 1; r <= maxRow; r++) {
    const row = worksheet.getRow(r);
    const sbdRaw = extractCellValue(row.getCell(sbdColNum).value);
    const sbdStr = sbdRaw !== null ? String(sbdRaw).trim() : "";

    const phachRaw =
      phachColNum > 0 ? extractCellValue(row.getCell(phachColNum).value) : null;
    const phachStr = phachRaw !== null ? String(phachRaw).trim() : "";

    let nonEmptyCount = 0;
    const cells: Record<string, string | number | null> = {};
    for (const h of headers) {
      const cellVal = extractCellValue(row.getCell(h.colNumber).value);
      cells[h.colLetter] = cellVal;
      if (cellVal !== null && String(cellVal).trim() !== "") {
        nonEmptyCount++;
      }
    }

    if (nonEmptyCount === 0) continue;
    if (isRepeatedHeaderRow(sbdStr, phachStr)) continue;

    // Skip footer/banner rows like "CHỮ KÝ CỦA CBCT" or repeated room titles where SBD & Mã Phách are empty
    const rowJoinedAscii = stripVietnameseDiacritics(
      Object.values(cells)
        .map((v) => String(v ?? ""))
        .join(" ")
    );
    if (
      !sbdStr &&
      !phachStr &&
      (rowJoinedAscii.includes("chu ky") ||
        rowJoinedAscii.includes("cbct") ||
        rowJoinedAscii.includes("phieu cham") ||
        rowJoinedAscii.includes("so gd") ||
        rowJoinedAscii.includes("tong so"))
    ) {
      continue;
    }

    const scoreCell = row.getCell(scoreColNum);
    const currentScore = extractCellValue(scoreCell.value);
    const fontName =
      scoreCell.font?.name || row.getCell(sbdColNum).font?.name || "Times New Roman";
    const hasBorder = Boolean(
      scoreCell.border &&
        (scoreCell.border.top ||
          scoreCell.border.bottom ||
          scoreCell.border.left ||
          scoreCell.border.right)
    );

    studentRows.push({
      rowNumber: r,
      sbd: sbdStr,
      normalizedSbd: normalizeSbdClient(sbdStr),
      maPhach: phachStr,
      normalizedPhach: normalizeSbdClient(phachStr),
      currentScore,
      cells,
      fontName,
      hasBorder,
    });
  }

  // Also scan all worksheets for SBD <-> MÃ PHÁCH pairs in case File Excel 2 has multiple sheets
  const allSheetsPhachPairs: Array<{
    sheetName: string;
    rowNumber: number;
    sbd: string;
    normalizedSbd: string;
    maPhach: string;
    normalizedPhach: string;
  }> = [];

  for (let wsIdx = 0; wsIdx < workbook.worksheets.length; wsIdx++) {
    const ws = workbook.worksheets[wsIdx];
    const wsBounds = getWorksheetActualBounds(ws);
    const cols =
      wsIdx === sheetIdx
        ? {
            headerRow: detectedHeaderRow,
            sbdCol: detectedSbdCol,
            phachCol: detectedPhachCol,
          }
        : detectSheetColumns(ws);

    if (!cols.sbdCol || !cols.phachCol) continue;
    const sCol = colLetterToNumber(cols.sbdCol);
    const pCol = colLetterToNumber(cols.phachCol);

    for (let r = cols.headerRow + 1; r <= wsBounds.maxRow; r++) {
      const row = ws.getRow(r);
      const rawSbd = extractCellValue(row.getCell(sCol).value);
      const rawPhach = extractCellValue(row.getCell(pCol).value);
      const sbdStr = rawSbd !== null ? String(rawSbd).trim() : "";
      const phachStr = rawPhach !== null ? String(rawPhach).trim() : "";
      if (!sbdStr && !phachStr) continue;
      if (isRepeatedHeaderRow(sbdStr, phachStr)) continue;
      const normSbd = normalizeSbdClient(sbdStr);
      if (!normSbd) continue;

      allSheetsPhachPairs.push({
        sheetName: ws.name,
        rowNumber: r,
        sbd: sbdStr,
        normalizedSbd: normSbd,
        maPhach: phachStr,
        normalizedPhach: normalizeSbdClient(phachStr),
      });
    }
  }

  const mergesCount =
    (worksheet.model && Array.isArray(worksheet.model.merges)
      ? worksheet.model.merges.length
      : 0) || 0;

  return {
    fileName: fileName || "Bang_Diem_Thi.xlsx",
    fileBase64: normalizedFileBase64,
    availableSheets,
    currentSheetIndex: sheetIdx,
    sheetName: worksheet.name,
    totalRows: maxRow,
    mergedCellsCount: mergesCount,
    detectedHeaderRow,
    detectedSbdCol,
    detectedPhachCol: detectedPhachCol || undefined,
    detectedScoreCol,
    titleRows,
    headers,
    studentRows,
    allSheetsPhachPairs,
  };
}

/**
 * 100% Client-Side Non-Destructive Excel Updater (Preserves all formatting, borders, merges, fonts)
 * Supports matching directly by SBD OR via 3-way SBD <-> MÃ PHÁCH <-> ĐIỂM BẰNG SỐ lookup.
 */
export async function exportUpdatedExcelClientSide(params: {
  fileBase64: string;
  fileName: string;
  headerRow: number;
  sbdCol: string;
  scoreCol: string;
  sheetIndex?: number;
  ocrRecords: Array<{ sbd: string; maPhach?: string; score: number }>;
  sbdToPhachMap?: Record<string, string>;
  phachToSbdMap?: Record<string, string>;
}) {
  const {
    fileBase64,
    fileName,
    headerRow,
    sbdCol,
    scoreCol,
    sheetIndex,
    ocrRecords,
    sbdToPhachMap,
    phachToSbdMap,
  } = params;

  const { workbook } = await loadExcelWorkbookResilient(fileBase64);

  const targetIdx =
    typeof sheetIndex === "number" &&
    sheetIndex >= 0 &&
    sheetIndex < workbook.worksheets.length
      ? sheetIndex
      : 0;
  const worksheet = workbook.worksheets[targetIdx] || workbook.worksheets[0];
  if (!worksheet) {
    throw new Error("File Excel không hợp lệ.");
  }

  // Build score lookup map indexed by SBD, canonical SBD, unpadded numeric SBD, and Mã Phách
  const ocrMap: Record<string, number> = {};
  const indexScoreKey = (code: string | undefined, val: number) => {
    if (!code) return;
    const norm = normalizeSbdClient(code);
    const canon = canonicalSbdKey(code);
    const unpad = unpaddedNumericKey(code);
    if (norm) ocrMap[norm] = val;
    if (canon) ocrMap[canon] = val;
    if (unpad) ocrMap[unpad] = val;
  };

  for (const rec of ocrRecords || []) {
    const val = parseVietnameseScoreClient(rec.score);
    if (val === null) continue;

    indexScoreKey(rec.sbd, val);

    if (rec.maPhach) {
      indexScoreKey(rec.maPhach, val);
      if (phachToSbdMap) {
        const resolved = resolvePhachInMap(rec.maPhach, phachToSbdMap);
        if (resolved) {
          indexScoreKey(resolved.matchedPhach, val);
          indexScoreKey(resolved.mappedSbd, val);
        }
      }
    }

    // Also check if `rec.sbd` itself is actually a Mã Phách code in `phachToSbdMap`
    if (phachToSbdMap) {
      const resolved = resolvePhachInMap(rec.sbd, phachToSbdMap);
      if (resolved) {
        indexScoreKey(resolved.matchedPhach, val);
        indexScoreKey(resolved.mappedSbd, val);
      }
    }
  }

  const sbdColNum = colLetterToNumber(sbdCol || "G");
  const scoreColNum = colLetterToNumber(scoreCol || "I");
  const startRow = (headerRow || 6) + 1;

  let matchedCount = 0;
  let untouchedCount = 0;
  const matchedDetails: Array<{
    rowNumber: number;
    sbd: string;
    maPhach?: string;
    score: number;
  }> = [];

  const { maxRow: exportMaxRow } = getWorksheetActualBounds(worksheet);
  for (let r = startRow; r <= exportMaxRow; r++) {
    const row = worksheet.getRow(r);
    const rawSbd = extractCellValue(row.getCell(sbdColNum).value);
    const normSbd = normalizeSbdClient(rawSbd);
    const canonSbd = canonicalSbdKey(rawSbd);
    const unpadSbd = unpaddedNumericKey(rawSbd);
    if (!normSbd && !canonSbd) continue;

    const linkedPhach =
      sbdToPhachMap?.[normSbd] ||
      sbdToPhachMap?.[canonSbd] ||
      sbdToPhachMap?.[unpadSbd] ||
      "";
    const normPhach = normalizeSbdClient(linkedPhach);
    const canonPhach = canonicalSbdKey(linkedPhach);

    const matchedVal =
      (normSbd && Object.prototype.hasOwnProperty.call(ocrMap, normSbd)
        ? ocrMap[normSbd]
        : undefined) ??
      (canonSbd && Object.prototype.hasOwnProperty.call(ocrMap, canonSbd)
        ? ocrMap[canonSbd]
        : undefined) ??
      (unpadSbd && Object.prototype.hasOwnProperty.call(ocrMap, unpadSbd)
        ? ocrMap[unpadSbd]
        : undefined) ??
      (normPhach && Object.prototype.hasOwnProperty.call(ocrMap, normPhach)
        ? ocrMap[normPhach]
        : undefined) ??
      (canonPhach && Object.prototype.hasOwnProperty.call(ocrMap, canonPhach)
        ? ocrMap[canonPhach]
        : undefined);

    if (matchedVal !== undefined) {
      const scoreCell = row.getCell(scoreColNum);
      const numericScore = Number(matchedVal);
      // Strictly only mutate .value as Float/Number, preserving all cell styles/borders/fonts
      scoreCell.value = numericScore;
      matchedCount++;
      matchedDetails.push({
        rowNumber: r,
        sbd: String(rawSbd).trim(),
        maPhach: linkedPhach || undefined,
        score: numericScore,
      });
    } else {
      untouchedCount++;
    }
  }

  const outBuffer = await workbook.xlsx.writeBuffer();
  const updatedExcelBase64 = arrayBufferToBase64(outBuffer);

  const mergesCount =
    (worksheet.model && Array.isArray(worksheet.model.merges)
      ? worksheet.model.merges.length
      : 0) || 0;

  const auditLines = [
    `[Kiểm định Cấu trúc Bảng tính Sau Khi So Khớp SBD ↔ MÃ PHÁCH ↔ ĐIỂM]`,
    ` - Trang tính đã xử lý: ${worksheet.name}`,
    ` - Số vùng gộp ô (Merged Cells) được bảo toàn: ${mergesCount}`,
    ` - Số ô cột ${scoreCol} (Điểm) đã ghi kiểu Float/Number: ${matchedCount}`,
    ...matchedDetails
      .slice(0, 12)
      .map(
        (d) =>
          `   + Hàng ${d.rowNumber} | SBD ${d.sbd}${
            d.maPhach ? ` (Mã phách: ${d.maPhach})` : ""
          } -> Ô ${scoreCol}${d.rowNumber} = ${d.score}`
      ),
  ];

  const entries = matchedDetails
    .map(
      (d) =>
        `    "${normalizeSbdClient(d.sbd)}": ${d.score},${
          d.maPhach ? `  # Mã phách: ${d.maPhach}` : ""
        }`
    )
    .join("\n");

  const openpyxlCode = `import re
import openpyxl

def normalize_code(value) -> str:
    """Chuẩn hóa mã Số Báo Danh / Mã Phách."""
    if value is None:
        return ""
    return re.sub(r"\\s+", "", str(value).strip()).replace(",", ".").upper()

def update_exam_scores(input_excel_path: str, output_excel_path: str):
    # 1. Dữ liệu (SBD -> Điểm số Float) sau khi khớp SBD (Hình 1) <-> MÃ PHÁCH (Hình 2) <-> ĐIỂM BẰNG SỐ (Hình 3)
    matched_sbd_scores: dict[str, float] = {
${entries || "    # Chưa có dữ liệu điểm"}
    }

    # 2. Mở file Excel nguồn (Hình 1) — giữ nguyên 100% định dạng, merge cells, borders, font
    wb = openpyxl.load_workbook(input_excel_path, data_only=False)
    sheet_names = wb.sheetnames
    ws = wb[sheet_names[${targetIdx}]] if len(sheet_names) > ${targetIdx} else wb.active

    START_ROW = ${startRow}
    SBD_COL = "${sbdCol}"
    SCORE_COL = "${scoreCol}"

    matched_count = 0

    # 3. Quét cột SBD (${sbdCol}) từ hàng ${startRow} trở đi và ghi điểm vào cột Điểm (${scoreCol}) thành Hình 4
    for row_idx in range(START_ROW, ws.max_row + 1):
        raw_sbd = ws[f"{SBD_COL}{row_idx}"].value
        norm_sbd = normalize_code(raw_sbd)

        if norm_sbd and norm_sbd in matched_sbd_scores:
            ws[f"{SCORE_COL}{row_idx}"].value = float(matched_sbd_scores[norm_sbd])
            matched_count += 1

    wb.save(output_excel_path)
    print(f"Hoàn tất! Đã khớp SBD - Mã Phách và điền điểm {matched_count} học sinh vào cột {SCORE_COL}.")

if __name__ == "__main__":
    update_exam_scores("${fileName}", "Da_Nhap_Diem_${fileName}")
`;

  return {
    updatedExcelBase64,
    outputFileName: `Da_Nhap_Diem_${fileName || "Bang_Diem_Thi_THCS_My_Xa.xlsx"}`,
    matchedCount,
    untouchedCount,
    matchedDetails,
    pythonAuditLog: auditLines.join("\n"),
    openpyxlCode,
  };
}

/**
 * Generates the exact 2-Excel Sample Bundle from the user's screenshots:
 * - Hình 1: BẢNG ĐIỂM THI MÔN: ANH 9 (K9.001 .. K9.005, Cột G = SBD, Cột I = Điểm)
 * - Hình 2: PHIẾU CHẤM BÀI THI MÔN TIẾNG ANH 9 (Cột B = SBD, Cột C = MÃ PHÁCH: A40, trống, A41, A42, A43)
 */
export async function generateSampleAnh9PhachBundleClientSide(): Promise<{
  rosterExcel: ExcelSheetData;
  phachExcel: ExcelSheetData;
}> {
  // 1. Build Hình 1: BẢNG ĐIỂM THI MÔN: ANH 9
  const wb1 = new ExcelJS.Workbook();
  const ws1 = wb1.addWorksheet("Bang_Diem_Anh_9", {
    views: [{ showGridLines: true }],
  });

  ws1.columns = [
    { key: "stt", width: 6 },        // A: STT
    { key: "hoten", width: 24 },     // B: Họ và tên
    { key: "ngaysinh", width: 15 },  // C: Ngày sinh
    { key: "gioi", width: 9 },       // D: Giới
    { key: "phongthi", width: 11 },  // E: Phòng thi
    { key: "diadiem", width: 12 },   // F: Địa điểm thi
    { key: "sbd", width: 14 },       // G: SBD
    { key: "made", width: 10 },      // H: Mã đề
    { key: "diem", width: 14 },      // I: Điểm
    { key: "ghichu", width: 12 },    // J: Ghi chú
  ];

  ws1.mergeCells("A1:D1");
  ws1.getCell("A1").value = "SỞ GIÁO DỤC VÀ ĐÀO TẠO TỈNH NINH BÌNH";
  ws1.getCell("A1").font = { name: "Times New Roman", size: 12, bold: false };
  ws1.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };

  ws1.mergeCells("A2:D2");
  ws1.getCell("A2").value = "TRƯỜNG THCS MỸ XÁ";
  ws1.getCell("A2").font = { name: "Times New Roman", size: 12, bold: true };
  ws1.getCell("A2").alignment = { horizontal: "center", vertical: "middle" };

  ws1.mergeCells("A3:J3");
  ws1.getCell("A3").value = "BẢNG ĐIỂM THI MÔN: ANH 9";
  ws1.getCell("A3").font = { name: "Times New Roman", size: 13, bold: true };
  ws1.getCell("A3").alignment = { horizontal: "center", vertical: "middle" };
  ws1.getRow(3).height = 24;

  const headerTitles1 = [
    "STT",
    "Họ và tên",
    "Ngày sinh",
    "Giới",
    "Phòng thi",
    "Địa điểm thi",
    "SBD",
    "Mã đề",
    "Điểm",
    "Ghi chú",
  ];
  const headerRow1 = ws1.getRow(6);
  headerRow1.height = 32;
  headerTitles1.forEach((title, idx) => {
    const cell = headerRow1.getCell(idx + 1);
    cell.value = title;
    cell.font = { name: "Times New Roman", size: 11, bold: true };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFEDEDED" },
    };
    cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    cell.border = {
      top: { style: "thin", color: { argb: "FF000000" } },
      bottom: { style: "thin", color: { argb: "FF000000" } },
      left: { style: "thin", color: { argb: "FF000000" } },
      right: { style: "thin", color: { argb: "FF000000" } },
    };
  });

  const students1 = [
    { stt: 1, hoten: "Đinh Thiện An", ngaysinh: "20/10/2012", gioi: "Nữ", phong: 1, diadiem: "", sbd: "K9.001", made: "", ghichu: "9A1" },
    { stt: 2, hoten: "Phùng Hà An", ngaysinh: "22/05/2012", gioi: "Nữ", phong: 1, diadiem: "", sbd: "K9.002", made: "", ghichu: "9A5" },
    { stt: 3, hoten: "Trần Khánh An", ngaysinh: "10/01/2012", gioi: "Nữ", phong: 1, diadiem: "", sbd: "K9.003", made: "", ghichu: "9A5" },
    { stt: 4, hoten: "Trần Ngọc Bảo An", ngaysinh: "02/07/2012", gioi: "Nữ", phong: 1, diadiem: "", sbd: "K9.004", made: "", ghichu: "9A4" },
    { stt: 5, hoten: "Trịnh Đặng Bảo An", ngaysinh: "25/02/2012", gioi: "Nữ", phong: 1, diadiem: "", sbd: "K9.005", made: "", ghichu: "9A6" },
  ];

  students1.forEach((student, index) => {
    const rowNum = 7 + index;
    const row = ws1.getRow(rowNum);
    row.height = 24;
    const values = [
      student.stt,
      student.hoten,
      student.ngaysinh,
      student.gioi,
      student.phong,
      student.diadiem,
      student.sbd,
      student.made,
      null, // Cột I: Điểm (Để trống như Hình 1, sẽ điền thành Hình 4)
      student.ghichu,
    ];
    values.forEach((val, colIdx) => {
      const cell = row.getCell(colIdx + 1);
      cell.value = val;
      cell.font = { name: "Times New Roman", size: 11, bold: false };
      cell.alignment = {
        horizontal: colIdx === 1 ? "left" : "center",
        vertical: "middle",
      };
      if (colIdx === 8) {
        cell.numFmt = "0.#";
      }
      cell.border = {
        top: { style: "thin", color: { argb: "FF000000" } },
        bottom: { style: "thin", color: { argb: "FF000000" } },
        left: { style: "thin", color: { argb: "FF000000" } },
        right: { style: "thin", color: { argb: "FF000000" } },
      };
    });
  });

  // 2. Build Hình 2: PHIẾU CHẤM BÀI THI - MÔN TIẾNG ANH 9 (Có cột SBD & MÃ PHÁCH)
  const wb2 = new ExcelJS.Workbook();
  const ws2 = wb2.addWorksheet("Phieu_Cham_Ma_Phach", {
    views: [{ showGridLines: true }],
  });

  ws2.columns = [
    { key: "stt", width: 8 },         // A: STT
    { key: "sbd", width: 16 },        // B: SBD
    { key: "maphach", width: 16 },    // C: MÃ PHÁCH
    { key: "diemso", width: 20 },     // D: ĐIỂM BẰNG SỐ
    { key: "diemchu", width: 24 },    // E: ĐIỂM BẰNG CHỮ
    { key: "ghichu", width: 18 },     // F: GHI CHÚ
  ];

  ws2.mergeCells("A1:D1");
  ws2.getCell("A1").value = "SỞ GD&ĐT NINH BÌNH";
  ws2.getCell("A1").font = { name: "Times New Roman", size: 12, bold: false };
  ws2.getCell("A1").alignment = { horizontal: "center", vertical: "middle" };

  ws2.getCell("E1").value = "PHIẾU CHẤM BÀI THI";
  ws2.getCell("E1").font = { name: "Times New Roman", size: 12, bold: true };
  ws2.getCell("E1").alignment = { horizontal: "center", vertical: "middle" };

  ws2.mergeCells("A2:D2");
  ws2.getCell("A2").value = "TRƯỜNG THCS MỸ XÁ";
  ws2.getCell("A2").font = { name: "Times New Roman", size: 12, bold: true, underline: true };
  ws2.getCell("A2").alignment = { horizontal: "center", vertical: "middle" };

  ws2.getCell("E2").value = "MÔN TIẾNG ANH 9";
  ws2.getCell("E2").font = { name: "Times New Roman", size: 12, bold: true, underline: true };
  ws2.getCell("E2").alignment = { horizontal: "center", vertical: "middle" };

  const headerTitles2 = [
    "STT",
    "SBD",
    "MÃ PHÁCH",
    "ĐIỂM BẰNG SỐ",
    "ĐIỂM BẰNG CHỮ",
    "GHI CHÚ",
  ];
  const headerRow2 = ws2.getRow(4);
  headerRow2.height = 28;
  headerTitles2.forEach((title, idx) => {
    const cell = headerRow2.getCell(idx + 1);
    cell.value = title;
    cell.font = { name: "Times New Roman", size: 11, bold: true };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFEDEDED" },
    };
    cell.alignment = { horizontal: "center", vertical: "middle" };
    cell.border = {
      top: { style: "thin", color: { argb: "FF000000" } },
      bottom: { style: "thin", color: { argb: "FF000000" } },
      left: { style: "thin", color: { argb: "FF000000" } },
      right: { style: "thin", color: { argb: "FF000000" } },
    };
  });

  const phachRows = [
    { stt: 1, sbd: "K9.001", maPhach: "A40" },
    { stt: 2, sbd: "K9.002", maPhach: "" },
    { stt: 3, sbd: "K9.003", maPhach: "A41" },
    { stt: 4, sbd: "K9.004", maPhach: "A42" },
    { stt: 5, sbd: "K9.005", maPhach: "A43" },
  ];

  phachRows.forEach((item, idx) => {
    const row = ws2.getRow(5 + idx);
    row.height = 28;
    const vals = [item.stt, item.sbd, item.maPhach || null, null, null, null];
    vals.forEach((v, colIdx) => {
      const cell = row.getCell(colIdx + 1);
      cell.value = v;
      cell.font = { name: "Times New Roman", size: 14, bold: false };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = {
        top: { style: "thin", color: { argb: "FF000000" } },
        bottom: { style: "thin", color: { argb: "FF000000" } },
        left: { style: "thin", color: { argb: "FF000000" } },
        right: { style: "thin", color: { argb: "FF000000" } },
      };
    });
  });

  const buf1 = await wb1.xlsx.writeBuffer();
  const buf2 = await wb2.xlsx.writeBuffer();

  const rosterExcel = await parseExcelClientSide({
    fileBase64: arrayBufferToBase64(buf1),
    fileName: "Hinh_1_Bang_Diem_Thi_Anh_9.xlsx",
    preferredHeaderRow: 6,
    preferredSbdCol: "G",
    preferredScoreCol: "I",
  });

  const phachExcel = await parseExcelClientSide({
    fileBase64: arrayBufferToBase64(buf2),
    fileName: "Hinh_2_Bang_Ma_Phach_Anh_9.xlsx",
    preferredHeaderRow: 4,
    preferredSbdCol: "B",
    preferredPhachCol: "C",
    preferredScoreCol: "D",
  });

  return { rosterExcel, phachExcel };
}

/**
 * Generates the single-Excel sample workbook (Môn Văn 6)
 */
export async function generateSampleExcelClientSide(): Promise<ExcelSheetData> {
  const { rosterExcel } = await generateSampleAnh9PhachBundleClientSide();
  return rosterExcel;
}
