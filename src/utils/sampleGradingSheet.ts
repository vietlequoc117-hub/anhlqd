export interface OcrRecord {
  id: string;
  sbd: string;
  rawSbd: string;
  maPhach?: string;
  score: number;
  rawScoreText: string;
  scoreInWords: string;
  confidence: "CAO" | "TRUNG_BINH" | "CAN_KIEM_TRA";
  notes: string;
  sourceImage: string;
}

export interface ExcelHeaderCol {
  colLetter: string;
  colNumber: number;
  label: string;
  width: number;
}

export interface ExcelStudentRow {
  rowNumber: number;
  sbd: string;
  normalizedSbd: string;
  maPhach?: string;
  normalizedPhach?: string;
  currentScore: number | string | null;
  cells: Record<string, string | number | null>;
  fontName?: string;
  hasBorder: boolean;
}

export interface ExcelSheetData {
  fileName: string;
  fileBase64: string;
  sheetName: string;
  currentSheetIndex?: number;
  availableSheets?: Array<{ index: number; name: string; rowCount: number }>;
  totalRows: number;
  mergedCellsCount: number;
  detectedHeaderRow: number;
  detectedSbdCol: string;
  detectedPhachCol?: string;
  detectedScoreCol: string;
  titleRows: Array<{ rowNumber: number; texts: string[] }>;
  headers: ExcelHeaderCol[];
  studentRows: ExcelStudentRow[];
  /** Cross-sheet SBD <-> Mã Phách pairs when loaded as File Excel 2 (Bảng Mã Phách) */
  allSheetsPhachPairs?: Array<{
    sheetName: string;
    rowNumber: number;
    sbd: string;
    normalizedSbd: string;
    maPhach: string;
    normalizedPhach: string;
  }>;
}

/**
 * Normalizes SBD or Mã Phách codes:
 * - Pure numeric SBDs: 80001, "80001", "80001.0", "8000I" -> "80001"
 * - Dotted alphanumeric SBDs: "K9.001", "K6.O25" -> "K9.001", "K6.025"
 * - Compact Mã Phách codes: "L32", "L3O", "A40", "A 41" -> "L32", "L30", "A40", "A41"
 */
export function normalizeSbdClient(raw: unknown): string {
  if (raw === null || raw === undefined) return "";
  let s = String(raw)
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, "")
    .trim()
    .replace(/\s+/g, "")
    .toUpperCase();

  if (!s) return "";

  // Strip trailing ".0" / ".00" if Excel/CSV serialized a numeric SBD like 80001.0
  if (/^\d+\.0+$/.test(s)) {
    s = s.replace(/\.0+$/, "");
  }

  s = s.replace(/[,_-]+/g, ".");

  // Pure digit-like SBD with OCR confusion (starts with digit, 4+ chars of [0-9OILS], e.g. "8000I" -> "80001")
  if (/^\d[0-9OILS]{3,9}$/.test(s)) {
    return s
      .replace(/O/g, "0")
      .replace(/[IL]/g, "1")
      .replace(/S/g, "5");
  }

  // Fix common OCR confusions in the numeric suffix of dotted SBD (e.g., K6.O25 -> K6.025, K9.0O1 -> K9.001)
  s = s.replace(/\.([0-9OILS]{2,6})$/, (_, suffix: string) => {
    const fixed = suffix
      .replace(/O/g, "0")
      .replace(/[IL]/g, "1")
      .replace(/S/g, "5");
    return `.${fixed}`;
  });

  // Fix OCR confusions in compact Mã Phách codes like "L3O" -> "L30", "A4O" -> "A40" (preserving leading letters like L, A)
  s = s.replace(/^([A-Z]{1,3})([0-9OILS]{1,5})$/, (_, prefix: string, digits: string) => {
    if (/[0-9O]/.test(digits)) {
      const fixed = digits
        .replace(/O/g, "0")
        .replace(/[IL]/g, "1")
        .replace(/S/g, "5");
      return `${prefix}${fixed}`;
    }
    return `${prefix}${digits}`;
  });

  return s;
}

/**
 * Produces a canonical lookup key without dots/punctuation (e.g., "K9.001" -> "K9001", "80001" -> "80001", "L32" -> "L32")
 * so minor punctuation differences never prevent VLOOKUP matching.
 */
export function canonicalSbdKey(raw: unknown): string {
  return normalizeSbdClient(raw).replace(/[^A-Z0-9]/g, "");
}

/**
 * Strips leading zeros ONLY for pure numeric SBDs (e.g. "080001" -> "80001") as a secondary fallback
 * when one Excel file stores SBD as Text with leading zero and another stores it as Number.
 */
export function unpaddedNumericKey(raw: unknown): string {
  const canon = canonicalSbdKey(raw);
  if (/^0+\d+$/.test(canon)) {
    return canon.replace(/^0+(?=\d)/, "");
  }
  return canon;
}

/**
 * Looks up a Mã Phách code in phachToSbdMap with safe fallback for common OCR leading-character confusions
 * (e.g., "132" or "I32" -> "L32" if "L32" exists in phachToSbdMap).
 */
export function resolvePhachInMap(
  rawPhach: string,
  phachToSbdMap: Record<string, string>
): { matchedPhach: string; mappedSbd: string } | null {
  const norm = normalizeSbdClient(rawPhach);
  const canon = canonicalSbdKey(rawPhach);
  if (!norm && !canon) return null;

  if (norm && phachToSbdMap[norm]) {
    return { matchedPhach: norm, mappedSbd: phachToSbdMap[norm] };
  }
  if (canon && phachToSbdMap[canon]) {
    return { matchedPhach: canon, mappedSbd: phachToSbdMap[canon] };
  }

  // Fallback for OCR confusing leading L/I/1 (e.g., "L32" read as "I32" or "132")
  if (/^[1I](\d{1,5})$/.test(canon)) {
    const candidateL = `L${canon.slice(1)}`;
    if (phachToSbdMap[candidateL]) {
      return { matchedPhach: candidateL, mappedSbd: phachToSbdMap[candidateL] };
    }
  }
  if (/^[L1](\d{1,5})$/.test(canon)) {
    const candidateI = `I${canon.slice(1)}`;
    if (phachToSbdMap[candidateI]) {
      return { matchedPhach: candidateI, mappedSbd: phachToSbdMap[candidateI] };
    }
  }

  return null;
}

/**
 * Parses a Vietnamese handwritten exam score on a 0.0 - 10.0 scale.
 * Handles:
 * - Standard comma/dot decimals: "9,25" -> 9.25, "8,75" -> 8.75, "7,00" -> 7, "8,5" -> 8.5, "8" -> 8
 * - Tall comma stroke read as '1' or '|': "9125" -> 9.25, "8175" -> 8.75, "813" -> 8.3, "710" -> 7.0
 * - Fast 2-digit or 3-digit scores without visible comma: "65" -> 6.5, "925" -> 9.25, "875" -> 8.75, "700" -> 7
 * - Crossed-out corrections where the final score is written on the right: "6,8 6,3" -> 6.3
 */
export function parseVietnameseScoreClient(raw: unknown): number | null {
  if (raw === null || raw === undefined) return null;

  const normalizeSingleNumericValue = (val: number, rawToken?: string): number | null => {
    if (Number.isNaN(val) || val < 0) return null;
    if (val <= 10) {
      return Math.round(val * 100) / 100;
    }
    const intVal = Math.round(val);
    const tokenStr = rawToken ? rawToken.replace(/[^0-9]/g, "") : String(intVal);

    // 100 or 1000 -> 10.0
    if (intVal === 100 || intVal === 1000) return 10;

    // 4-digit number where the 2nd digit is '1' (tall comma stroke in 2-decimal score, e.g., 9125 -> 9.25, 8175 -> 8.75)
    if (tokenStr.length === 4 && tokenStr[1] === "1") {
      const d1 = parseInt(tokenStr[0], 10);
      const dec = parseInt(tokenStr.slice(2), 10);
      const converted = d1 + dec / 100;
      if (converted >= 0 && converted <= 10) {
        return Math.round(converted * 100) / 100;
      }
    }

    // 3-digit number where the middle digit is '1' (tall comma stroke, e.g., 813 -> 8.3, 710 -> 7.0)
    if (tokenStr.length === 3 && tokenStr[1] === "1") {
      const d1 = parseInt(tokenStr[0], 10);
      const d3 = parseInt(tokenStr[2], 10);
      const converted = d1 + d3 / 10;
      if (converted >= 0 && converted <= 10) {
        return Math.round(converted * 100) / 100;
      }
    }

    // 3-digit integer 101..999 on a 10-point grading sheet (e.g., 925 -> 9.25, 875 -> 8.75, 700 -> 7)
    if (intVal >= 101 && intVal <= 999) {
      const converted = intVal / 100;
      if (converted >= 0 && converted <= 10) {
        return Math.round(converted * 100) / 100;
      }
    }

    // 2-digit integer 11..99 on a 10-point grading sheet (e.g., 65 -> 6.5, 83 -> 8.3)
    if (intVal >= 11 && intVal <= 99) {
      const d1 = Math.floor(intVal / 10);
      const d2 = intVal % 10;
      const converted = d1 + d2 / 10;
      if (converted >= 0 && converted <= 10) {
        return Math.round(converted * 100) / 100;
      }
    }

    return null;
  };

  if (typeof raw === "number") {
    return normalizeSingleNumericValue(raw);
  }

  let str = String(raw).trim();
  if (!str) return null;

  // Replace common handwritten decimal separators between digits (comma, pipe, slash, colon, semicolon) with '.'
  str = str.replace(/(\d)\s*[,|/:;]\s*(\d)/g, "$1.$2").replace(/,/g, ".");

  // Extract all numeric tokens; evaluate from right to left so crossed-out left scores (e.g. "6,8 6,3") yield 6.3
  const tokens = Array.from(str.matchAll(/\d+(?:\.\d+)?/g)).map((m) => m[0]);
  if (tokens.length === 0) return null;

  for (let i = tokens.length - 1; i >= 0; i--) {
    const tok = tokens[i];
    const parsed = parseFloat(tok);
    const normalized = normalizeSingleNumericValue(parsed, tok);
    if (normalized !== null) {
      return normalized;
    }
  }

  return null;
}

export function generateSampleGradingSheetImage(): {
  name: string;
  mimeType: string;
  dataUrl: string;
} {
  return {
    name: "Phieu_Cham_Bai_Thi.png",
    mimeType: "image/png",
    dataUrl: "",
  };
}
