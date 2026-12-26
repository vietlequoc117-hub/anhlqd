import Tesseract from "tesseract.js";
import {
  OcrRecord,
  normalizeSbdClient,
  canonicalSbdKey,
  unpaddedNumericKey,
  resolvePhachInMap,
  parseVietnameseScoreClient,
} from "./sampleGradingSheet";

const VN_WORD_TO_DIGIT: Record<string, number> = {
  không: 0,
  khong: 0,
  một: 1,
  mot: 1,
  mốt: 1,
  hai: 2,
  ba: 3,
  bốn: 4,
  bon: 4,
  tư: 4,
  tu: 4,
  năm: 5,
  nam: 5,
  lăm: 5,
  lam: 5,
  sáu: 6,
  sau: 6,
  bảy: 7,
  bay: 7,
  bẩy: 7,
  tám: 8,
  tam: 8,
  chín: 9,
  chin: 9,
  mười: 10,
  muoi: 10,
};

export function parseScoreFromVietnameseWords(text: string): {
  score: number;
  matchedPhrase: string;
} | null {
  const lower = text
    .toLowerCase()
    .replace(/[.,;|()[\]]/g, " ")
    .replace(/\s+/g, " ")
    .trim();

  if (!lower) return null;

  const tokens = lower.split(" ");
  for (let i = 0; i < tokens.length; i++) {
    const w1 = tokens[i];
    if (Object.prototype.hasOwnProperty.call(VN_WORD_TO_DIGIT, w1)) {
      const d1 = VN_WORD_TO_DIGIT[w1];
      const next1 = tokens[i + 1] || "";
      const next2 = tokens[i + 2] || "";

      if (
        (next1 === "phẩy" ||
          next1 === "phay" ||
          next1 === "chấm" ||
          next1 === "cham" ||
          next1 === "điểm" ||
          next1 === "diem") &&
        Object.prototype.hasOwnProperty.call(VN_WORD_TO_DIGIT, next2)
      ) {
        const d2 = VN_WORD_TO_DIGIT[next2];
        if (d1 <= 9 && d2 <= 9) {
          return {
            score: Math.round((d1 + d2 / 10) * 0.1 * 1000) / 100,
            matchedPhrase: `${w1} ${next1} ${next2}`,
          };
        }
      }

      if (next1 === "rưỡi" || next1 === "ruoi") {
        if (d1 <= 9) {
          return {
            score: d1 + 0.5,
            matchedPhrase: `${w1} ${next1}`,
          };
        }
      }

      if (
        next1 === "điểm" ||
        next1 === "diem" ||
        next1 === "chẵn" ||
        next1 === "chan"
      ) {
        return {
          score: d1,
          matchedPhrase: `${w1} ${next1}`,
        };
      }
    }
  }

  return null;
}

/**
 * Extracts and cleans the SBD/Mã Phách column and Score column,
 * removing horizontal table grid lines and upscaling 2x so Tesseract can read rows cleanly.
 */
async function prepareTableColumnCrops(dataUrl: string): Promise<{
  sbdCropUrl: string;
  scoreCropUrl: string;
  fullCleanUrl: string;
}> {
  return new Promise((resolve) => {
    const img = new Image();
    img.crossOrigin = "anonymous";
    img.onload = () => {
      const W = img.width;
      const H = img.height;
      const srcCanvas = document.createElement("canvas");
      srcCanvas.width = W;
      srcCanvas.height = H;
      const srcCtx = srcCanvas.getContext("2d");
      if (!srcCtx) {
        resolve({ sbdCropUrl: dataUrl, scoreCropUrl: dataUrl, fullCleanUrl: dataUrl });
        return;
      }
      srcCtx.fillStyle = "#FFFFFF";
      srcCtx.fillRect(0, 0, W, H);
      srcCtx.drawImage(img, 0, 0, W, H);
      const rgba = srcCtx.getImageData(0, 0, W, H).data;

      const lum = new Float32Array(W * H);
      for (let i = 0; i < W * H; i++) {
        lum[i] =
          0.299 * rgba[i * 4] +
          0.587 * rgba[i * 4 + 1] +
          0.114 * rgba[i * 4 + 2];
      }

      // Detect whether handwritten pink/red scores sit in 5-col band (x: 24%..42%) or 6-col band (x: 37%..58%)
      const sY = Math.round(H * 0.175);
      const sH = Math.max(100, Math.round(H * 0.65));

      const computeRedInkMask = (cX: number, cW: number) => {
        const mask = new Uint8Array(cW * sH);
        let inkCount = 0;
        for (let y = 0; y < sH; y++) {
          const gy = Math.min(H - 1, sY + y);
          let pR = 0,
            pG = 0,
            pB = 0,
            cnt = 0;
          for (let x = Math.max(0, cW - 25); x < cW - 2; x++) {
            const idx = (gy * W + Math.min(W - 1, cX + x)) * 4;
            pR += rgba[idx];
            pG += rgba[idx + 1];
            pB += rgba[idx + 2];
            cnt++;
          }
          if (cnt > 0) {
            pR /= cnt;
            pG /= cnt;
            pB /= cnt;
          }
          const baseRG = pR - pG;
          const baseRB = pR - pB;

          for (let x = 0; x < cW; x++) {
            const idx = (gy * W + Math.min(W - 1, cX + x)) * 4;
            const r = rgba[idx],
              g = rgba[idx + 1],
              b = rgba[idx + 2];
            const darkG = pG - g;
            const redRG = r - g - baseRG;
            const redRB = r - b - baseRB;
            // Relaxed threshold so faint pink/light-red ink (e.g. 9,25) is cleanly captured
            if (darkG > 5 && (redRG > 3 || redRB > 4)) {
              mask[y * cW + x] = 1;
              inkCount++;
            }
          }
        }
        return { mask, inkCount };
      };

      const band5X = Math.round(W * 0.24);
      const band5W = Math.max(40, Math.round(W * 0.18));
      const band6X = Math.round(W * 0.37);
      const band6W = Math.max(40, Math.round(W * 0.21));

      const res5 = computeRedInkMask(band5X, band5W);
      const res6 = computeRedInkMask(band6X, band6W);
      const isSixColLayout = res6.inkCount > res5.inkCount * 1.15;

      // 1. SBD / Mã Phách Column Crop (widen to cover both SBD & MÃ PHÁCH on 6-col sheets)
      const sX = Math.round(W * (isSixColLayout ? 0.085 : 0.098));
      const sW = Math.max(40, Math.round(W * (isSixColLayout ? 0.285 : 0.15)));

      const sbdBin = new Uint8Array(sW * sH);
      for (let y = 0; y < sH; y++) {
        const gy = Math.min(H - 1, sY + y);
        let sum = 0;
        for (let x = 0; x < sW; x++) {
          sum += lum[gy * W + Math.min(W - 1, sX + x)];
        }
        const rowMean = sum / sW;
        for (let x = 0; x < sW; x++) {
          const gx = Math.min(W - 1, sX + x);
          const gyUp = Math.max(0, gy - 8);
          const gyDn = Math.min(H - 1, gy + 8);
          const localBg = Math.max(
            rowMean,
            0.5 * (lum[gyUp * W + gx] + lum[gyDn * W + gx])
          );
          sbdBin[y * sW + x] = localBg - lum[gy * W + gx] > 21 ? 0 : 255;
        }
      }

      const sbdCleaned = new Uint8Array(sbdBin);
      for (let y = 3; y < sH - 3; y++) {
        let blackCnt = 0;
        for (let x = 0; x < sW; x++) {
          if (sbdBin[y * sW + x] === 0) blackCnt++;
        }
        if (blackCnt > sW * 0.4) {
          for (let dy = -1; dy <= 1; dy++) {
            const yy = y + dy;
            for (let x = 0; x < sW; x++) {
              if (
                sbdBin[(y - 3) * sW + x] === 0 &&
                sbdBin[(y + 3) * sW + x] === 0
              ) {
                sbdCleaned[yy * sW + x] = 0;
              } else {
                sbdCleaned[yy * sW + x] = 255;
              }
            }
          }
        }
      }

      const scale = 2;
      const sbdCanvas = document.createElement("canvas");
      sbdCanvas.width = sW * scale;
      sbdCanvas.height = sH * scale;
      const sbdCtx = sbdCanvas.getContext("2d");
      let sbdCropUrl = dataUrl;
      if (sbdCtx) {
        const outImg = sbdCtx.createImageData(sW * scale, sH * scale);
        for (let y = 0; y < sH * scale; y++) {
          const sy = Math.floor(y / scale);
          for (let x = 0; x < sW * scale; x++) {
            const sx = Math.floor(x / scale);
            const v = sbdCleaned[sy * sW + sx];
            const idx = (y * sW * scale + x) * 4;
            outImg.data[idx] = v;
            outImg.data[idx + 1] = v;
            outImg.data[idx + 2] = v;
            outImg.data[idx + 3] = 255;
          }
        }
        sbdCtx.putImageData(outImg, 0, 0);
        sbdCropUrl = sbdCanvas.toDataURL("image/png");
      }

      // 2. Score Column Crop isolating Red/Pink handwritten ink
      const cW = isSixColLayout ? band6W : band5W;
      const cH = sH;
      const scoreMask = isSixColLayout ? res6.mask : res5.mask;

      const scoreCanvas = document.createElement("canvas");
      scoreCanvas.width = cW * scale;
      scoreCanvas.height = cH * scale;
      const scoreCtx = scoreCanvas.getContext("2d");
      let scoreCropUrl = dataUrl;
      if (scoreCtx) {
        const outScore = scoreCtx.createImageData(cW * scale, cH * scale);
        outScore.data.fill(255);
        for (let y = 1; y < cH - 1; y++) {
          for (let x = 1; x < cW - 1; x++) {
            if (scoreMask[y * cW + x]) {
              for (let dy = 0; dy < scale; dy++) {
                for (let dx = 0; dx < scale; dx++) {
                  const uy = y * scale + dy;
                  const ux = x * scale + dx;
                  const idx = (uy * cW * scale + ux) * 4;
                  outScore.data[idx] = 0;
                  outScore.data[idx + 1] = 0;
                  outScore.data[idx + 2] = 0;
                  outScore.data[idx + 3] = 255;
                }
              }
            }
          }
        }
        scoreCtx.putImageData(outScore, 0, 0);
        scoreCropUrl = scoreCanvas.toDataURL("image/png");
      }

      resolve({
        sbdCropUrl,
        scoreCropUrl,
        fullCleanUrl: dataUrl,
      });
    };
    img.onerror = () =>
      resolve({ sbdCropUrl: dataUrl, scoreCropUrl: dataUrl, fullCleanUrl: dataUrl });
    img.src = dataUrl;
  });
}

/**
 * Matches a noisy OCR SBD or Mã Phách line (e.g. "80001 L32", "L32", "80001", "A40", "K9.001")
 * to the canonical knownCodes list.
 */
function matchCodeTokenToKnownIndex(
  rawLine: string,
  knownCodes: string[]
): number {
  const parts = rawLine
    .split(/[\s|;]+/)
    .map((t) => t.trim())
    .filter(Boolean);
  const candidates = Array.from(new Set([...parts, rawLine]));

  for (const tok of candidates) {
    const cleaned = canonicalSbdKey(tok);
    const unpadded = unpaddedNumericKey(tok);
    if (!cleaned) continue;

    // 1. Exact canonical or unpadded numeric match (e.g. "80001", "L32", "A40", "K6025")
    for (let i = 0; i < knownCodes.length; i++) {
      const kCanon = canonicalSbdKey(knownCodes[i]);
      const kUnpad = unpaddedNumericKey(knownCodes[i]);
      if (kCanon === cleaned || (unpadded && kUnpad === unpadded)) {
        return i;
      }
    }

    // 2. Leading L/I/1 confusion recovery for Mã Phách (e.g. "I32" or "132" -> "L32")
    if (/^[1IL](\d{1,5})$/.test(cleaned)) {
      const digits = cleaned.slice(1);
      for (const prefix of ["L", "I"]) {
        const alt = `${prefix}${digits}`;
        for (let i = 0; i < knownCodes.length; i++) {
          if (canonicalSbdKey(knownCodes[i]) === alt) {
            return i;
          }
        }
      }
    }
  }

  // 3. Fallback: match by trailing 3-4 digit number for longer SBDs (e.g. "80001", "K6.025")
  for (const tok of candidates) {
    const cleaned = canonicalSbdKey(tok);
    const trailing4 = cleaned.match(/(\d{4})$/);
    if (trailing4) {
      const suffix = trailing4[1];
      for (let i = 0; i < knownCodes.length; i++) {
        if (canonicalSbdKey(knownCodes[i]).endsWith(suffix)) {
          return i;
        }
      }
    }
    const trailing3 = cleaned.match(/(\d{3})$/);
    if (trailing3 && cleaned.length >= 4) {
      const suffix = trailing3[1];
      for (let i = 0; i < knownCodes.length; i++) {
        const kc = canonicalSbdKey(knownCodes[i]);
        if (kc.length >= 4 && kc.endsWith(suffix)) {
          return i;
        }
      }
    }
  }

  return -1;
}

/**
 * Runs Local Browser OCR using Column-Cropped Grid-Line Removal + Known-Code Sequence Alignment.
 * Supports both direct SBD sheets and Mã Phách sheets (via phachToSbdMap).
 */
export async function runLocalBrowserOcr(params: {
  images: Array<{ name: string; mimeType: string; dataUrl: string }>;
  knownSbds: string[];
  phachToSbdMap?: Record<string, string>;
  onProgress?: (statusText: string, percent: number) => void;
}): Promise<OcrRecord[]> {
  const { images, knownSbds, phachToSbdMap, onProgress } = params;
  const results: OcrRecord[] = [];

  const knownPhachs = phachToSbdMap ? Object.keys(phachToSbdMap) : [];
  const activeKnownCodes = knownPhachs.length > 0 ? knownPhachs : knownSbds;

  for (let imgIdx = 0; imgIdx < images.length; imgIdx++) {
    const img = images[imgIdx];
    onProgress?.(
      `Đang tách cột Mã Phách / SBD & Điểm trên bảng (${imgIdx + 1}/${images.length}): ${img.name}...`,
      20
    );

    const { sbdCropUrl, scoreCropUrl } = await prepareTableColumnCrops(
      img.dataUrl
    );

    const worker = await Tesseract.createWorker("eng");
    await worker.setParameters({
      tessedit_pageseg_mode: "6" as any,
      tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789.,-",
    });

    onProgress?.(
      `Đang đọc cột Mã Phách / SBD (${imgIdx + 1}/${images.length}): ${img.name}...`,
      50
    );
    const sbdRes = await worker.recognize(sbdCropUrl);

    await worker.setParameters({
      tessedit_pageseg_mode: "6" as any,
      tessedit_char_whitelist: "0123456789.,",
    });
    onProgress?.(
      `Đang đọc cột Điểm (${imgIdx + 1}/${images.length}): ${img.name}...`,
      80
    );
    const scoreRes = await worker.recognize(scoreCropUrl);
    await worker.terminate();

    const rawCodeLines = (sbdRes.data.text || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter((l) => l.length >= 2);

    const rawScoreLines = (scoreRes.data.text || "")
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);

    let alignedCodes: string[] = [];
    if (activeKnownCodes.length > 0 && rawCodeLines.length >= 2) {
      const offsets: number[] = [];
      rawCodeLines.forEach((line, rowIdx) => {
        const matchedIdx = matchCodeTokenToKnownIndex(line, activeKnownCodes);
        if (matchedIdx >= 0) {
          offsets.push(matchedIdx - rowIdx);
        }
      });

      if (offsets.length >= 2) {
        offsets.sort((a, b) => a - b);
        const startOffset = Math.max(
          0,
          offsets[Math.floor(offsets.length / 2)]
        );
        const rowCount = Math.min(
          Math.max(rawCodeLines.length, 24),
          25,
          activeKnownCodes.length - startOffset
        );
        for (let r = 0; r < rowCount; r++) {
          alignedCodes.push(normalizeSbdClient(activeKnownCodes[startOffset + r]));
        }
      }
    }

    if (alignedCodes.length === 0) {
      for (const line of rawCodeLines) {
        if (activeKnownCodes.length > 0) {
          let idx = matchCodeTokenToKnownIndex(line, activeKnownCodes);
          if (idx >= 0) {
            alignedCodes.push(normalizeSbdClient(activeKnownCodes[idx]));
          } else if (knownSbds.length > 0 && activeKnownCodes !== knownSbds) {
            idx = matchCodeTokenToKnownIndex(line, knownSbds);
            if (idx >= 0) {
              alignedCodes.push(normalizeSbdClient(knownSbds[idx]));
            }
          }
        } else {
          const tokens = line.split(/[\s|;]+/).filter(Boolean);
          for (const tok of tokens) {
            const norm = normalizeSbdClient(tok);
            if (/^\d{4,8}$/.test(norm) || /^[A-Z]{1,3}\d\.?\d{1,4}$/.test(norm)) {
              alignedCodes.push(norm);
              break;
            }
          }
        }
      }
    }

    const parsedScores: number[] = [];
    for (const sLine of rawScoreLines) {
      const p = parseVietnameseScoreClient(sLine);
      if (p !== null) {
        parsedScores.push(p);
      }
    }

    for (let r = 0; r < alignedCodes.length; r++) {
      const code = alignedCodes[r];
      const scoreVal = parsedScores[r] ?? null;
      if (scoreVal !== null) {
        const resolvedPhach = phachToSbdMap
          ? resolvePhachInMap(code, phachToSbdMap)
          : null;
        const mappedSbd = resolvedPhach ? resolvedPhach.mappedSbd : code;
        const matchedPhach = resolvedPhach ? resolvedPhach.matchedPhach : undefined;
        const isPhach = Boolean(resolvedPhach);
        const rawText = String(scoreVal).replace(".", ",");
        results.push({
          id: `local-${img.name}-${r}-${Date.now()}`,
          sbd: mappedSbd,
          rawSbd: code,
          maPhach: matchedPhach,
          score: scoreVal,
          rawScoreText: rawText,
          scoreInWords: "",
          confidence: "TRUNG_BINH",
          notes: isPhach
            ? `Khớp Mã phách ${matchedPhach} → SBD ${mappedSbd} (${rawText} → ${scoreVal})`
            : `Trích xuất Local OCR (${rawText} → ${scoreVal})`,
          sourceImage: img.name,
        });
      }
    }
  }

  onProgress?.("Hoàn tất trích xuất!", 100);
  return results;
}

/**
 * Parses bulk pasted text or table rows (e.g. "A40 8", "A41 8,50", or "K9.001 8,5")
 */
export function parseBulkPastedScores(
  rawPaste: string,
  knownSbds: string[],
  phachToSbdMap?: Record<string, string>
): OcrRecord[] {
  const lines = rawPaste
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);

  const records: OcrRecord[] = [];

  lines.forEach((line, idx) => {
    const parts = line.split(/[\t;|-]+|\s{2,}|\s+/);
    if (parts.length >= 2) {
      const possibleCode = normalizeSbdClient(parts[0]);
      const rawScoreStr = parts[parts.length - 1];
      const parsedScore = parseVietnameseScoreClient(rawScoreStr);

      if (
        possibleCode &&
        parsedScore !== null &&
        /[A-Z0-9]{2,}/.test(possibleCode)
      ) {
        // Also support 3-column paste like "80001 L32 9,25"
        const secondCode =
          parts.length >= 3 ? normalizeSbdClient(parts[1]) : "";
        const resolved1 = phachToSbdMap
          ? resolvePhachInMap(possibleCode, phachToSbdMap)
          : null;
        const resolved2 =
          !resolved1 && secondCode && phachToSbdMap
            ? resolvePhachInMap(secondCode, phachToSbdMap)
            : null;
        const resolved = resolved1 || resolved2;

        const mappedSbd = resolved ? resolved.mappedSbd : possibleCode;
        const matchedPhach = resolved ? resolved.matchedPhach : undefined;
        const isPhach = Boolean(resolved);

        records.push({
          id: `paste-${idx}-${Date.now()}`,
          sbd: mappedSbd,
          rawSbd: parts[0],
          maPhach: matchedPhach,
          score: parsedScore,
          rawScoreText: rawScoreStr,
          scoreInWords: "",
          confidence: "CAO",
          notes: isPhach
            ? `Dán nhanh Mã phách ${matchedPhach} → SBD ${mappedSbd}: "${rawScoreStr}" → ${parsedScore}`
            : `Dán nhanh: "${rawScoreStr}" → ${parsedScore}`,
          sourceImage: "Dán hàng loạt",
        });
        return;
      }
    }

    const singleScore = parseVietnameseScoreClient(line);
    if (singleScore !== null && idx < knownSbds.length) {
      const targetSbd = normalizeSbdClient(knownSbds[idx]);
      records.push({
        id: `paste-seq-${idx}-${Date.now()}`,
        sbd: targetSbd,
        rawSbd: targetSbd,
        score: singleScore,
        rawScoreText: line,
        scoreInWords: "",
        confidence: "CAO",
        notes: `Gán theo thứ tự SBD #${idx + 1}: "${line}" → ${singleScore}`,
        sourceImage: "Dán theo thứ tự SBD",
      });
    }
  });

  return records;
}
