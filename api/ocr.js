import { GoogleGenAI, Type } from "@google/genai";

function normalizeSbd(raw) {
  if (raw === null || raw === undefined) return "";
  let s = String(raw)
    .replace(/[\u200B-\u200D\uFEFF\u00A0]/g, "")
    .trim()
    .replace(/\s+/g, "")
    .toUpperCase();

  if (!s) return "";

  // Strip trailing ".0" / ".00" for pure numeric SBDs serialized as floats (e.g. "80001.0" -> "80001")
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

  s = s.replace(/\.([0-9OILS]{2,6})$/, (_, suffix) => {
    const fixed = suffix
      .replace(/O/g, "0")
      .replace(/[IL]/g, "1")
      .replace(/S/g, "5");
    return `.${fixed}`;
  });

  // Preserve leading letter(s) of Mã Phách (e.g. L32, A40) and fix digit suffix confusions (L3O -> L30)
  s = s.replace(/^([A-Z]{1,3})([0-9OILS]{1,5})$/, (_, prefix, digits) => {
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

function canonicalSbdKey(raw) {
  return normalizeSbd(raw).replace(/[^A-Z0-9]/g, "");
}

function unpaddedNumericKey(raw) {
  const canon = canonicalSbdKey(raw);
  if (/^0+\d+$/.test(canon)) {
    return canon.replace(/^0+(?=\d)/, "");
  }
  return canon;
}

function resolvePhachInMap(rawPhach, phachMap) {
  const norm = normalizeSbd(rawPhach);
  const canon = canonicalSbdKey(rawPhach);
  if (!norm && !canon) return null;

  if (norm && phachMap.has(norm)) {
    return { matchedPhach: norm, mappedSbd: phachMap.get(norm) };
  }
  if (canon && phachMap.has(canon)) {
    return { matchedPhach: canon, mappedSbd: phachMap.get(canon) };
  }

  // Safe fallback if OCR misread leading 'L' as 'I' or '1' (e.g., "L32" -> "I32" or "132")
  if (/^[1I](\d{1,5})$/.test(canon)) {
    const candidateL = `L${canon.slice(1)}`;
    if (phachMap.has(candidateL)) {
      return { matchedPhach: candidateL, mappedSbd: phachMap.get(candidateL) };
    }
  }
  if (/^[L1](\d{1,5})$/.test(canon)) {
    const candidateI = `I${canon.slice(1)}`;
    if (phachMap.has(candidateI)) {
      return { matchedPhach: candidateI, mappedSbd: phachMap.get(candidateI) };
    }
  }

  return null;
}

function parseVietnameseScore(raw) {
  if (raw === null || raw === undefined) return null;

  const normalizeSingleNumericValue = (val, rawToken) => {
    if (Number.isNaN(val) || val < 0) return null;
    if (val <= 10) {
      return Math.round(val * 100) / 100;
    }
    const intVal = Math.round(val);
    const tokenStr = rawToken ? rawToken.replace(/[^0-9]/g, "") : String(intVal);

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

  str = str.replace(/(\d)\s*[,|/:;]\s*(\d)/g, "$1.$2").replace(/,/g, ".");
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

export const config = {
  api: {
    bodyParser: {
      sizeLimit: "15mb",
    },
  },
  maxDuration: 60,
};

export default async function handler(req, res) {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "Content-Type");

  if (req.method === "OPTIONS") {
    return res.status(200).end();
  }

  const apiKey =
    process.env.GEMINI_API_KEY ||
    process.env.VITE_GEMINI_API_KEY ||
    process.env.GOOGLE_API_KEY ||
    process.env.GOOGLE_GENERATIVE_AI_API_KEY;

  if (req.method === "GET") {
    return res.status(200).json({
      ok: true,
      runtime: "vercel-serverless",
      hasApiKey: Boolean(apiKey),
    });
  }

  if (req.method !== "POST") {
    return res.status(405).json({ error: "Method Not Allowed" });
  }

  try {
    const body = typeof req.body === "string" ? JSON.parse(req.body) : req.body || {};
    const { images, knownSbds, phachToSbdMap } = body;

    if (!images || !Array.isArray(images) || images.length === 0) {
      return res.status(400).json({ error: "Vui lòng tải lên ít nhất 1 ảnh phiếu chấm." });
    }

    if (!apiKey) {
      return res.status(503).json({
        errorCode: "MISSING_GEMINI_API_KEY",
        error:
          "Chưa cấu hình GEMINI_API_KEY trên Vercel (Project Settings -> Environment Variables -> GEMINI_API_KEY).",
      });
    }

    const ai = new GoogleGenAI({
      apiKey,
      httpOptions: {
        timeout: 24000,
      },
    });

    const MODEL_POOL = [
      "gemini-3.1-flash-lite",
      "gemini-2.5-flash",
      "gemini-3.1-flash-lite",
    ];

    const knownCanonicalMap = new Map();
    if (Array.isArray(knownSbds)) {
      for (const k of knownSbds) {
        const norm = normalizeSbd(k);
        const canon = canonicalSbdKey(k);
        const unpad = unpaddedNumericKey(k);
        if (norm) knownCanonicalMap.set(norm, norm);
        if (canon && norm) knownCanonicalMap.set(canon, norm);
        if (unpad && norm && !knownCanonicalMap.has(unpad)) {
          knownCanonicalMap.set(unpad, norm);
        }
      }
    }

    const phachMap = new Map();
    const sbdToPhach = new Map();
    if (phachToSbdMap && typeof phachToSbdMap === "object") {
      for (const [pKey, sVal] of Object.entries(phachToSbdMap)) {
        const normP = normalizeSbd(pKey);
        const canonP = canonicalSbdKey(pKey);
        const normS = normalizeSbd(sVal);
        const canonS = canonicalSbdKey(sVal);
        const unpadS = unpaddedNumericKey(sVal);
        if (normP && normS) {
          phachMap.set(normP, normS);
          if (canonP) phachMap.set(canonP, normS);
          sbdToPhach.set(normS, normP);
          if (canonS) sbdToPhach.set(canonS, normP);
          if (unpadS) sbdToPhach.set(unpadS, normP);
        }
      }
    }

    const extractedRecords = [];

    for (const img of images) {
      const base64Clean = img.data.includes(",") ? img.data.split(",")[1] : img.data;

      let parsedRows = null;
      let lastModelError = null;

      for (let attempt = 0; attempt < MODEL_POOL.length; attempt++) {
        const modelName = MODEL_POOL[attempt];
        try {
          const timeoutPromise = new Promise((_, reject) =>
            setTimeout(() => reject(new Error(`Timeout on ${modelName}`)), 18000)
          );

          const response = await Promise.race([
            ai.models.generateContent({
              model: modelName,
              contents: {
                parts: [
                  {
                    inlineData: {
                      mimeType: img.mimeType || "image/jpeg",
                      data: base64Clean,
                    },
                  },
                  {
                    text: `Bạn là chuyên gia OCR bảng điểm và "PHIẾU CHẤM BÀI THI" tại Việt Nam.
Hãy đọc TOÀN BỘ TẤT CẢ CÁC DÒNG từ dòng đầu tiên đến dòng cuối cùng trong bảng của bức ảnh này (bảng có thể có 5, 20, 25 hoặc 35+ dòng, TUYỆT ĐỐI KHÔNG ĐƯỢC DỪNG Ở 5 DÒNG ĐẦU).

QUY TẮC BẮT BUỘC:
1. Trích xuất ĐẦY ĐỦ 100% các dòng có ghi điểm trong bảng. Bỏ qua các dòng mà ô "ĐIỂM BẰNG SỐ" hoàn toàn để trống.
2. Đọc chính xác cột "SBD" và cột "MÃ PHÁCH":
   - Nếu bảng có CẢ 2 CỘT "SBD" (ví dụ dạng số thuần: "80001", "80002", "80003", "80004", "80005" hoặc dạng chữ+số: "K6.001", "K9.001") VÀ "MÃ PHÁCH" (ví dụ: "L32", "L33", "L34", "L35", "L36", "A40", "A41"...): BẮT BUỘC trả về chính xác cột SBD vào trường "rawSbd" và cột MÃ PHÁCH vào trường "maPhach".
   - Nếu bảng CHỈ CÓ cột "MÃ PHÁCH" (ví dụ: "L32", "A40"...): trả về mã phách vào cả "rawSbd" và "maPhach".
   - Nếu bảng CHỈ CÓ cột "SBD" (ví dụ: "80001", "K6.025"...): trả về SBD vào "rawSbd" và để trống "maPhach".
   - LƯU Ý: Không nhầm chữ cái đầu trong Mã Phách như "L" trong "L32", "L33" thành số "1" ("132"); giữ nguyên đầy đủ mọi chữ số của SBD (ví dụ đủ 5 chữ số "80001").
3. Cột "ĐIỂM BẰNG SỐ" (thường viết tay bằng bút mực đỏ nhạt / hồng nhạt / đỏ đậm / xanh):
   - Chú ý đặc trưng chữ viết tay giáo viên Việt Nam (kể cả nét mực đỏ/hồng rất nhạt trên bản scan):
     + Điểm có thể là số nguyên ("8"), 1 chữ số thập phân ("8,5") hoặc 2 chữ số thập phân ("9,25", "8,75", "7,00", "8,50", "6,25"): đọc chính xác nguyên văn vào "rawScoreText" và đổi thành số thực chuẩn vào "normalizedScore" (9.25, 8.75, 7, 8.5, 6.25).
     + Dấu phẩy "," viết tay nhanh rất hay kéo dài thành nét sổ dọc giống chữ số "1" hoặc "|" (ví dụ "9,25" nhìn giống "9125", "8,3" giống "813", "7,0" giống "710"). Hãy hiểu đó là số thập phân trên thang điểm 0-10.
     + Đôi khi viết nhanh quên dấu phẩy: "925" = 9.25, "875" = 8.75, "850" = 8.5, "65" = 6.5.
     + Nếu trong ô có điểm bị gạch xóa ở bên trái và điểm viết lại ở bên phải, BẮT BUỘC lấy điểm viết lại hợp lệ ở bên phải.
4. Quy đổi chuẩn xác sang số thực dấu chấm động (float) nằm trong khoảng từ 0.0 đến 10.0.
5. Trả về danh sách JSON theo thứ tự từ trên xuống dưới.`,
                  },
                ],
              },
              config: {
                responseMimeType: "application/json",
                responseSchema: {
                  type: Type.OBJECT,
                  properties: {
                    rows: {
                      type: Type.ARRAY,
                      items: {
                        type: Type.OBJECT,
                        properties: {
                          rawSbd: {
                            type: Type.STRING,
                            description: "SBD nguyên bản đọc được từ ảnh (VD: 80001, 80002, K9.001, hoặc mã phách nếu bảng chỉ có cột MÃ PHÁCH)",
                          },
                          maPhach: {
                            type: Type.STRING,
                            description: "Mã phách đọc được ở cột MÃ PHÁCH nếu có (VD: L32, L33, A40, A41)",
                          },
                          rawScoreText: {
                            type: Type.STRING,
                            description: "Chuỗi điểm viết tay nguyên bản đọc được (VD: 9,25, 8,75, 7,00, 8,50, 8)",
                          },
                          normalizedScore: {
                            type: Type.NUMBER,
                            description: "Điểm số thực từ 0.0 đến 10.0 sau khi quy đổi dấu phẩy thành dấu chấm (VD: 9.25, 8.75, 7, 8.5)",
                          },
                          scoreInWords: {
                            type: Type.STRING,
                            description: "Cột điểm bằng chữ nếu có",
                          },
                          confidence: {
                            type: Type.STRING,
                            description: "CAO, TRUNG_BINH, hoặc CAN_KIEM_TRA",
                          },
                          notes: {
                            type: Type.STRING,
                            description: "Ghi chú nếu có gạch xóa hoặc sửa điểm",
                          },
                        },
                        required: ["rawSbd", "rawScoreText", "normalizedScore", "confidence"],
                      },
                    },
                  },
                  required: ["rows"],
                },
              },
            }),
            timeoutPromise,
          ]);

          const jsonText = response.text || "{}";
          const parsed = JSON.parse(jsonText);
          if (parsed && Array.isArray(parsed.rows) && parsed.rows.length > 0) {
            parsedRows = parsed.rows;
            break;
          }
        } catch (err) {
          lastModelError = err;
          if (attempt < MODEL_POOL.length - 1) {
            await new Promise((r) => setTimeout(r, 400));
          }
        }
      }

      if (!parsedRows) {
        throw lastModelError || new Error("Không thể nhận diện ảnh phiếu chấm.");
      }

      for (const item of parsedRows) {
        let codeNorm = normalizeSbd(item.rawSbd || item.maPhach);
        if (!codeNorm) continue;

        const canon = canonicalSbdKey(codeNorm);
        const unpad = unpaddedNumericKey(codeNorm);
        if (knownCanonicalMap.has(codeNorm)) {
          codeNorm = knownCanonicalMap.get(codeNorm);
        } else if (knownCanonicalMap.has(canon)) {
          codeNorm = knownCanonicalMap.get(canon);
        } else if (knownCanonicalMap.has(unpad)) {
          codeNorm = knownCanonicalMap.get(unpad);
        }

        let detectedPhach = normalizeSbd(item.maPhach || "");
        let finalSbd = codeNorm;

        // Priority 1: Resolve via explicit maPhach in phachMap (supports fuzzy L/I/1 recovery)
        const resolvedFromExplicit = detectedPhach
          ? resolvePhachInMap(detectedPhach, phachMap)
          : null;
        // Priority 2: Check if rawSbd itself is actually a Mã Phách code
        const resolvedFromCode = resolvePhachInMap(codeNorm, phachMap);

        if (resolvedFromExplicit) {
          detectedPhach = resolvedFromExplicit.matchedPhach;
          finalSbd = resolvedFromExplicit.mappedSbd;
        } else if (resolvedFromCode) {
          detectedPhach = resolvedFromCode.matchedPhach;
          finalSbd = resolvedFromCode.mappedSbd;
        } else {
          // Priority 3: codeNorm is already an SBD; fill in its linked Mã Phách if present
          const linkedP =
            sbdToPhach.get(codeNorm) ||
            sbdToPhach.get(canon) ||
            sbdToPhach.get(unpad);
          if (linkedP) {
            detectedPhach = linkedP;
          }
        }

        let finalScore = null;
        if (
          typeof item.normalizedScore === "number" &&
          !Number.isNaN(item.normalizedScore) &&
          item.normalizedScore >= 0 &&
          item.normalizedScore <= 10
        ) {
          finalScore = Math.round(item.normalizedScore * 100) / 100;
        } else {
          finalScore =
            parseVietnameseScore(item.rawScoreText) ??
            parseVietnameseScore(item.normalizedScore);
        }

        if (finalScore === null) continue;

        extractedRecords.push({
          id: `${finalSbd}-${Math.random().toString(36).slice(2, 7)}`,
          sbd: finalSbd,
          rawSbd: item.rawSbd || codeNorm,
          maPhach: detectedPhach || (finalSbd !== codeNorm ? codeNorm : undefined),
          score: finalScore,
          rawScoreText: String(item.rawScoreText || finalScore),
          scoreInWords: item.scoreInWords || "",
          confidence:
            item.confidence === "CAO" ||
            item.confidence === "TRUNG_BINH" ||
            item.confidence === "CAN_KIEM_TRA"
              ? item.confidence
              : "CAO",
          notes:
            detectedPhach && finalSbd !== detectedPhach
              ? `Khớp Mã phách ${detectedPhach} → SBD ${finalSbd} (${item.rawScoreText} → ${finalScore})`
              : item.notes || `Chuẩn hóa (${item.rawScoreText} → ${finalScore})`,
          sourceImage: img.name,
        });
      }
    }

    return res.status(200).json({ records: extractedRecords });
  } catch (error) {
    return res.status(500).json({
      error: error?.message || "Lỗi trong quá trình nhận diện chữ viết tay OCR.",
    });
  }
}
