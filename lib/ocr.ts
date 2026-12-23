/**
 * Smart browser-side OCR engine built on Tesseract.js.
 *
 * Plain Tesseract (default PSM 3 on raw RGB pixels) works well on black-and-white
 * scans, but struggles on colorful posters, flyers, and screenshots with dark
 * banners, icons, and photos — hallucinating photo textures as garbage text and
 * missing stylized/sparse text.
 *
 * This engine:
 *  1. Normalizes & enhances the image (upscales tiny images, luminance grayscale,
 *     1%-99% autocontrast stretch, gentle unsharp mask).
 *  2. Auto-detects clean documents vs. colorful posters/graphics.
 *  3. For clean documents, uses fast single-pass PSM 3 preserving exact paragraphs.
 *  4. For posters/photos/graphics, runs multi-pass recognition on a single reused
 *     worker (PSM 3 + PSM 11 sparse + 0.6x downscaled PSM 11 for oversized display
 *     headlines), fuses overlapping word bounding boxes by confidence & word
 *     completeness, filters low-confidence photo/icon artifacts, and reconstructs
 *     clean reading-order lines.
 */

export type OcrMode = "auto" | "document" | "poster";

export type OcrProgress = {
  progress: number; // 0..100
  status: string;
};

export type OcrResult = {
  text: string;
  previewUrl: string;
  usedMode: "document" | "poster";
  wordCount: number;
};

type BBox = { x0: number; y0: number; x1: number; y1: number };

type OcrWordCandidate = {
  text: string;
  conf: number;
  bbox: BBox;
};

type PreparedImages = {
  previewUrl: string;
  enhancedBlob: Blob;
  smallBlob: Blob | null;
  smallScale: number;
  width: number;
  height: number;
  looksLikeGraphicPoster: boolean;
};

function canvasToPngBlob(canvas: HTMLCanvasElement): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (b) => (b ? resolve(b) : reject(new Error("Canvas export failed"))),
      "image/png",
    );
  });
}

function buildEnhancedGrayCanvas(src: HTMLCanvasElement): {
  grayCanvas: HTMLCanvasElement;
  looksLikeGraphicPoster: boolean;
} {
  const w = src.width;
  const h = src.height;
  const srcCtx = src.getContext("2d", { willReadFrequently: true });
  const grayCanvas = document.createElement("canvas");
  grayCanvas.width = w;
  grayCanvas.height = h;
  const outCtx = grayCanvas.getContext("2d");
  if (!srcCtx || !outCtx) {
    return { grayCanvas: src, looksLikeGraphicPoster: false };
  }

  const imgData = srcCtx.getImageData(0, 0, w, h);
  const d = imgData.data;
  const n = w * h;
  const lum = new Uint8Array(n);
  const hist = new Uint32Array(256);

  let colorfulPixels = 0;
  let darkPixels = 0;
  let lightPixels = 0;

  for (let i = 0, p = 0; i < d.length; i += 4, p++) {
    const r = d[i];
    const g = d[i + 1];
    const b = d[i + 2];
    const y = Math.round(0.299 * r + 0.587 * g + 0.114 * b);
    lum[p] = y;
    hist[y]++;

    const maxC = Math.max(r, g, b);
    const minC = Math.min(r, g, b);
    if (maxC - minC > 42 && maxC > 55) colorfulPixels++;
    if (y < 90) darkPixels++;
    else if (y > 205) lightPixels++;
  }

  const colorfulRatio = colorfulPixels / Math.max(1, n);
  const darkRatio = darkPixels / Math.max(1, n);
  const lightRatio = lightPixels / Math.max(1, n);
  // Graphic posters/photos have noticeable color saturation or large dark banner/photo areas.
  const looksLikeGraphicPoster = colorfulRatio > 0.14 || darkRatio > 0.22 || lightRatio < 0.52;

  // 1%-99% percentile autocontrast stretch
  const lowCut = Math.floor(n * 0.01);
  const highCut = Math.floor(n * 0.99);
  let acc = 0;
  let lo = 0;
  let hi = 255;
  for (let v = 0; v < 256; v++) {
    acc += hist[v];
    if (acc >= lowCut) {
      lo = v;
      break;
    }
  }
  acc = 0;
  for (let v = 0; v < 256; v++) {
    acc += hist[v];
    if (acc >= highCut) {
      hi = v;
      break;
    }
  }
  const span = Math.max(16, hi - lo);
  const stretched = new Uint8Array(n);
  for (let p = 0; p < n; p++) {
    const v = ((lum[p] - lo) * 255) / span;
    stretched[p] = v < 0 ? 0 : v > 255 ? 255 : Math.round(v);
  }

  // Gentle 3x3 unsharp mask to crisp up text edges without amplifying compression noise.
  const outImg = outCtx.createImageData(w, h);
  const od = outImg.data;
  const amount = 0.55;
  for (let y = 0; y < h; y++) {
    const yUp = y > 0 ? y - 1 : 0;
    const yDn = y < h - 1 ? y + 1 : h - 1;
    const rowOff = y * w;
    const upOff = yUp * w;
    const dnOff = yDn * w;
    for (let x = 0; x < w; x++) {
      const xLt = x > 0 ? x - 1 : 0;
      const xRt = x < w - 1 ? x + 1 : w - 1;
      const c = stretched[rowOff + x];
      const avg =
        (stretched[upOff + xLt] +
          stretched[upOff + x] +
          stretched[upOff + xRt] +
          stretched[rowOff + xLt] +
          c +
          stretched[rowOff + xRt] +
          stretched[dnOff + xLt] +
          stretched[dnOff + x] +
          stretched[dnOff + xRt]) /
        9;
      const diff = c - avg;
      const sharpened = Math.abs(diff) > 3 ? c + diff * amount : c;
      const clamped = sharpened < 0 ? 0 : sharpened > 255 ? 255 : Math.round(sharpened);
      const oi = (rowOff + x) * 4;
      od[oi] = clamped;
      od[oi + 1] = clamped;
      od[oi + 2] = clamped;
      od[oi + 3] = 255;
    }
  }
  outCtx.putImageData(outImg, 0, 0);

  return { grayCanvas, looksLikeGraphicPoster };
}

async function prepareOcrImages(file: File): Promise<PreparedImages> {
  const objectUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Could not decode image"));
      el.src = objectUrl;
    });

    const natW = img.naturalWidth || img.width;
    const natH = img.naturalHeight || img.height;

    // Preview canvas at original aspect ratio (white background for transparent PNG/WebP).
    const previewCanvas = document.createElement("canvas");
    previewCanvas.width = natW;
    previewCanvas.height = natH;
    const pCtx = previewCanvas.getContext("2d");
    if (!pCtx) throw new Error("Canvas context unavailable");
    pCtx.fillStyle = "#ffffff";
    pCtx.fillRect(0, 0, natW, natH);
    pCtx.drawImage(img, 0, 0);
    const previewBlob = await canvasToPngBlob(previewCanvas);
    const previewUrl = URL.createObjectURL(previewBlob);
    URL.revokeObjectURL(objectUrl);

    // Normalize working resolution: upscale small images to ~1600px, cap huge photos at 2200px.
    const maxDim = Math.max(natW, natH);
    let workScale = 1;
    if (maxDim < 1200) {
      workScale = Math.min(2.2, 1600 / maxDim);
    } else if (maxDim > 2200) {
      workScale = 2200 / maxDim;
    }

    const workW = Math.max(1, Math.round(natW * workScale));
    const workH = Math.max(1, Math.round(natH * workScale));
    const workCanvas = document.createElement("canvas");
    workCanvas.width = workW;
    workCanvas.height = workH;
    const wCtx = workCanvas.getContext("2d");
    if (!wCtx) throw new Error("Canvas context unavailable");
    wCtx.imageSmoothingEnabled = true;
    wCtx.imageSmoothingQuality = "high";
    wCtx.fillStyle = "#ffffff";
    wCtx.fillRect(0, 0, workW, workH);
    wCtx.drawImage(previewCanvas, 0, 0, workW, workH);

    const { grayCanvas, looksLikeGraphicPoster } = buildEnhancedGrayCanvas(workCanvas);
    const enhancedBlob = await canvasToPngBlob(grayCanvas);

    // Prepare a 0.6x downscaled grayscale copy for oversized poster display headlines.
    let smallBlob: Blob | null = null;
    const smallScale = 0.6;
    if (Math.max(workW, workH) >= 950) {
      const sw = Math.max(1, Math.round(workW * smallScale));
      const sh = Math.max(1, Math.round(workH * smallScale));
      const smallCanvas = document.createElement("canvas");
      smallCanvas.width = sw;
      smallCanvas.height = sh;
      const sCtx = smallCanvas.getContext("2d");
      if (sCtx) {
        sCtx.imageSmoothingEnabled = true;
        sCtx.imageSmoothingQuality = "high";
        sCtx.drawImage(grayCanvas, 0, 0, sw, sh);
        smallBlob = await canvasToPngBlob(smallCanvas);
      }
    }

    return {
      previewUrl,
      enhancedBlob,
      smallBlob,
      smallScale,
      width: workW,
      height: workH,
      looksLikeGraphicPoster,
    };
  } catch (e) {
    URL.revokeObjectURL(objectUrl);
    throw e;
  }
}

function cleanToken(raw: string): string {
  // Strip decorative icon/bullet prefix glyphs that Tesseract merges onto adjacent words.
  return raw
    .trim()
    .replace(/^[«»<>•◦▪▫►▶✔✓☑■□●○~]+/, "")
    .replace(/[«»■□]+$/, "")
    .trim();
}

const VALID_SHORT_WORDS = new Set([
  "a", "i", "am", "an", "as", "at", "be", "by", "do", "go", "he", "hi", "if", "in",
  "is", "it", "me", "my", "no", "of", "ok", "on", "or", "so", "to", "up", "us", "we",
  "ta", "id", "hr", "pm", "vs", "all", "and", "are", "but", "can", "day", "did", "dit",
  "end", "far", "fee", "for", "get", "got", "had", "has", "her", "him", "his", "how",
  "its", "job", "lab", "let", "may", "new", "not", "now", "off", "old", "one", "oop",
  "our", "out", "own", "pay", "per", "put", "run", "say", "see", "set", "she", "six",
  "tas", "tax", "ten", "the", "too", "top", "try", "two", "use", "via", "was", "way",
  "who", "why", "win", "yes", "yet", "you",
]);

function isNoiseWord(rawText: string, conf: number, bbox: BBox, imgW: number, imgH: number): boolean {
  const txt = cleanToken(rawText);
  if (!txt) return true;
  if (conf < 58) return true;

  const boxW = Math.max(1, bbox.x1 - bbox.x0);
  const boxH = Math.max(1, bbox.y1 - bbox.y0);
  // Ignore impossibly huge boxes (background photo regions) or microscopic specks
  if (boxH < 6 || boxW > imgW * 0.92 || boxH > imgH * 0.35) return true;

  const alnum = (txt.match(/[A-Za-z0-9]/g) || []).length;
  const sym = txt.length - alnum;

  // Single-character tokens: only keep valid single-char words, digits, &, |, or dashes at very high confidence.
  if (txt.length === 1) {
    if (/^[aIA0-9&|—–-]$/.test(txt) && conf >= 88) return false;
    return true;
  }

  // Pure punctuation/symbols: only keep clean dashes/arrows at high confidence.
  if (alnum === 0) {
    if (/^[—–-]{1,2}$/.test(txt) && conf >= 80) return false;
    return true;
  }

  // Symbol-heavy noise like "(Q)", "<n", "=n", "pq.", "<p", "[1]", "[3"
  const isNumericOrMoney = /^[0-9%$€£.,:/()+-]+$/.test(txt);
  const isParenWord = /^\([A-Za-z0-9!.-]+\)$/.test(txt);
  if (sym >= alnum && !isNumericOrMoney && !isParenWord) {
    return true;
  }
  if (/^\([A-Za-z0-9]\)$/.test(txt) && conf < 92) {
    // Icon circle misread like "(Q)" or "(0)"
    return true;
  }

  // Filter out trailing/internal corrupted punctuation fragments at moderate confidence (e.g. "Opportun;", "Bette,")
  if (/[;:,]$/.test(txt) && conf < 78) {
    return true;
  }

  // 2-3 char suspicious tokens that aren't normal words, numbers, or percentages
  if (txt.length <= 3 && !isNumericOrMoney && !isParenWord) {
    const lettersOnly = txt.replace(/[^A-Za-z]/g, "");
    const low = lettersOnly.toLowerCase();
    const isAllCaps = lettersOnly.length >= 2 && lettersOnly === lettersOnly.toUpperCase();
    if (!VALID_SHORT_WORDS.has(low)) {
      if (conf < 88 || sym > 0) return true;
      if (lettersOnly.length <= 2 && conf < 96) return true;
    } else if (isAllCaps && lettersOnly.length <= 2 && !/^(TA|ID|HR|PM|AM|IT|AI|ML|CS|US|UK|OK|NO|OF|IN|ON|TO|BY|AT|AS|IS|WE|OR)$/.test(lettersOnly) && conf < 92) {
      // Drop low-confidence all-caps logo noise like "AN" matching lowercase article "an"
      return true;
    }
  }

  // Filter out words with internal weird punctuation like "Opportyp;" or "se#58"
  if (/[A-Za-z][#$%^&*_=+\\|<>{}[\]]+[A-Za-z0-9]/.test(txt) && conf < 90) {
    return true;
  }

  return false;
}

function boxOverlapRatio(a: BBox, b: BBox): number {
  const ix0 = Math.max(a.x0, b.x0);
  const iy0 = Math.max(a.y0, b.y0);
  const ix1 = Math.min(a.x1, b.x1);
  const iy1 = Math.min(a.y1, b.y1);
  const iw = Math.max(0, ix1 - ix0);
  const ih = Math.max(0, iy1 - iy0);
  const inter = iw * ih;
  if (inter <= 0) return 0;
  const areaA = Math.max(1, (a.x1 - a.x0) * (a.y1 - a.y0));
  const areaB = Math.max(1, (b.x1 - b.x0) * (b.y1 - b.y0));
  return inter / Math.min(areaA, areaB);
}

function scoreCandidate(c: OcrWordCandidate): number {
  const lenBonus = Math.min(c.text.length, 14) * 2.2;
  const cleanWordBonus = /^[A-Za-z0-9][A-Za-z0-9'.,:%&()\/!?—–-]*$/.test(c.text) ? 4 : 0;
  return c.conf + lenBonus + cleanWordBonus;
}

function fusePosterWords(
  passes: OcrWordCandidate[][],
  imgW: number,
  imgH: number,
): string {
  const all: OcrWordCandidate[] = [];
  for (const pass of passes) {
    for (const w of pass) {
      if (isNoiseWord(w.text, w.conf, w.bbox, imgW, imgH)) continue;
      const cleaned = cleanToken(w.text);
      if (cleaned) {
        all.push({ text: cleaned, conf: w.conf, bbox: w.bbox });
      }
    }
  }
  if (all.length === 0) return "";

  // Prefer higher-confidence, more complete words when two passes detect the same region.
  all.sort((a, b) => scoreCandidate(b) - scoreCandidate(a));

  const kept: OcrWordCandidate[] = [];
  for (const cand of all) {
    const overlapsExisting = kept.some((k) => boxOverlapRatio(cand.bbox, k.bbox) > 0.36);
    if (!overlapsExisting) {
      kept.push(cand);
    }
  }

  // Group kept words into visual lines by vertical center overlap,
  // NEVER merging two words whose horizontal spans overlap (prevents stacked card lines from interleaving).
  kept.sort((a, b) => a.bbox.y0 - b.bbox.y0 || a.bbox.x0 - b.bbox.x0);
  const lines: { y0: number; y1: number; words: OcrWordCandidate[] }[] = [];

  for (const w of kept) {
    const wMidY = (w.bbox.y0 + w.bbox.y1) / 2;
    const wH = Math.max(8, w.bbox.y1 - w.bbox.y0);
    let target: (typeof lines)[number] | null = null;
    for (const l of lines) {
      const lMidY = (l.y0 + l.y1) / 2;
      const lH = Math.max(8, l.y1 - l.y0);
      if (Math.abs(wMidY - lMidY) > Math.min(wH, lH) * 0.5) continue;
      const horizConflict = l.words.some(
        (existing) => Math.min(w.bbox.x1, existing.bbox.x1) - Math.max(w.bbox.x0, existing.bbox.x0) > 2,
      );
      if (!horizConflict) {
        target = l;
        break;
      }
    }
    if (target) {
      target.words.push(w);
      target.y0 = Math.min(target.y0, w.bbox.y0);
      target.y1 = Math.max(target.y1, w.bbox.y1);
    } else {
      lines.push({ y0: w.bbox.y0, y1: w.bbox.y1, words: [w] });
    }
  }

  lines.sort((a, b) => a.y0 - b.y0);

  const outLines: string[] = [];
  for (const l of lines) {
    l.words.sort((a, b) => a.bbox.x0 - b.bbox.x0);
    // Strip stray leading/trailing pipes or lone icon noise at line boundaries.
    const words = [...l.words];
    while (words.length > 0 && /^[|—–-]$/.test(words[0].text)) words.shift();
    while (words.length > 0 && /^[|—–-]$/.test(words[words.length - 1].text)) words.pop();
    if (words.length === 0) continue;

    // Drop single-word lines that are still short all-caps fragments with < 93 conf (e.g. "VERS!", "ND")
    if (
      words.length === 1 &&
      words[0].text.length <= 5 &&
      words[0].conf < 93 &&
      !VALID_SHORT_WORDS.has(words[0].text.toLowerCase()) &&
      !/^\d+%?$/.test(words[0].text)
    ) {
      continue;
    }

    let lineStr = "";
    for (let i = 0; i < words.length; i++) {
      if (i > 0) {
        const prev = words[i - 1];
        const cur = words[i];
        const h = Math.max(10, cur.bbox.y1 - cur.bbox.y0);
        const gap = cur.bbox.x0 - prev.bbox.x1;
        lineStr += gap > h * 3.0 ? "   |   " : " ";
      }
      lineStr += words[i].text;
    }
    // Collapse accidental double separators like "|   |"
    lineStr = lineStr.replace(/\|\s+\|/g, "|").trim();
    if (lineStr) outLines.push(lineStr);
  }

  return outLines.join("\n");
}

function mapRawWords(
  words: { text: string; confidence: number; bbox: BBox }[] | undefined,
  invScale = 1,
): OcrWordCandidate[] {
  if (!words) return [];
  return words
    .filter((w) => w.text && w.text.trim().length > 0)
    .map((w) => ({
      text: w.text,
      conf: w.confidence,
      bbox: {
        x0: w.bbox.x0 * invScale,
        y0: w.bbox.y0 * invScale,
        x1: w.bbox.x1 * invScale,
        y1: w.bbox.y1 * invScale,
      },
    }));
}

function cleanDocumentText(rawText: string): string {
  return rawText
    .replace(/\r\n/g, "\n")
    .split("\n")
    .map((line) => line.replace(/[ \t]+$/g, ""))
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

export async function extractTextFromImage(
  file: File,
  mode: OcrMode,
  onProgress?: (p: OcrProgress) => void,
): Promise<OcrResult> {
  onProgress?.({ progress: 5, status: "Enhancing image contrast and resolution…" });
  const prepared = await prepareOcrImages(file);

  const Tesseract = (await import("tesseract.js")).default;
  let phaseBase = 10;
  let phaseSpan = 40;

  const worker = await Tesseract.createWorker("eng", 1, {
    logger: (m) => {
      if (m.status === "recognizing text") {
        onProgress?.({
          progress: Math.min(99, Math.round(phaseBase + m.progress * phaseSpan)),
          status:
            phaseBase < 45
              ? "Reading text from your image…"
              : "Scanning banners, columns and fine print…",
        });
      } else if (m.status === "loading language traineddata") {
        onProgress?.({ progress: 8, status: "Loading English OCR dictionary…" });
      } else if (m.status === "initializing api" || m.status === "loading tesseract core") {
        onProgress?.({ progress: 6, status: "Loading OCR engine…" });
      }
    },
  });

  try {
    // Pass 1: Standard automatic page segmentation (PSM 3) on enhanced grayscale
    phaseBase = 12;
    phaseSpan = mode === "document" ? 85 : 35;
    await worker.setParameters({ tessedit_pageseg_mode: Tesseract.PSM.AUTO });
    const pass1 = await worker.recognize(prepared.enhancedBlob);
    const p1Words = mapRawWords(pass1.data.words, 1);

    // Measure Pass 1 quality to decide whether Auto mode can finish fast as a clean document
    const validP1 = p1Words.filter((w) => w.conf >= 60);
    const noiseRatio = p1Words.length > 0 ? 1 - validP1.length / p1Words.length : 1;
    const meanConf = pass1.data.confidence || 0;

    const usePosterMode =
      mode === "poster" ||
      (mode === "auto" &&
        (prepared.looksLikeGraphicPoster || meanConf < 82 || noiseRatio > 0.18));

    if (!usePosterMode) {
      const cleaned = cleanDocumentText(pass1.data.text);
      if (cleaned) {
        onProgress?.({ progress: 100, status: "" });
        return {
          text: cleaned,
          previewUrl: prepared.previewUrl,
          usedMode: "document",
          wordCount: cleaned.split(/\s+/).filter(Boolean).length,
        };
      }
    }

    // Pass 2: Sparse text mode (PSM 11) on enhanced grayscale — catches badges, pills, phone numbers & icons
    phaseBase = 48;
    phaseSpan = prepared.smallBlob ? 26 : 48;
    await worker.setParameters({ tessedit_pageseg_mode: Tesseract.PSM.SPARSE_TEXT });
    const pass2 = await worker.recognize(prepared.enhancedBlob);
    const p2Words = mapRawWords(pass2.data.words, 1);

    // Pass 3: Sparse text mode on 0.6x downscaled image — catches oversized/slanted poster headlines cleanly
    const passes: OcrWordCandidate[][] = [p1Words, p2Words];
    if (prepared.smallBlob) {
      phaseBase = 75;
      phaseSpan = 22;
      const pass3 = await worker.recognize(prepared.smallBlob);
      passes.push(mapRawWords(pass3.data.words, 1 / prepared.smallScale));
    }

    const fused = fusePosterWords(passes, prepared.width, prepared.height);
    const finalText = fused || cleanDocumentText(pass1.data.text);
    if (!finalText) {
      throw new Error("No text was found in this image. Try a clearer image with printed text.");
    }

    onProgress?.({ progress: 100, status: "" });
    return {
      text: finalText,
      previewUrl: prepared.previewUrl,
      usedMode: "poster",
      wordCount: finalText.split(/\s+/).filter(Boolean).length,
    };
  } finally {
    await worker.terminate();
  }
}
