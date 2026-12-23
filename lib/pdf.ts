const WORKER_SRC = "/pdf.worker.min.js";

type RawTextItem = {
  str: string;
  x: number;
  y: number;
  width: number;
  fontSize: number;
  fontName: string;
  fontFamily: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
  color: string;
};

export type PdfRun = {
  text: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
  fontSize: number;
  fontFamily?: string;
  color?: string;
};

export type PdfLine = {
  text: string;
  runs: PdfRun[];
  x: number;
  rightX: number;
  y: number;
  fontSize: number;
  indentPt: number;
  spaceBefore: boolean;
};

export type PdfRichItem = {
  str: string;
  x: number;
  y: number;
  width: number;
  fontSize: number;
  fontName: string;
  fontFamily: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
  color: string;
};

export type PdfRectBox = {
  x1: number;
  x2: number;
  y1: number;
  y2: number;
  color: string;
};

export type PdfRuleLine = {
  dir: "H" | "V";
  x1: number;
  x2: number;
  y1: number;
  y2: number;
  thickness: number;
  color: string;
};

export type PdfRichPage = {
  pageNumber: number;
  widthPt: number;
  heightPt: number;
  items: PdfRichItem[];
  rects: PdfRectBox[];
  rules: PdfRuleLine[];
};

type StyleInfo = {
  fontFamily?: string;
};

function rgbToHex(r: number, g: number, b: number): string {
  const isUnit = r <= 1 && g <= 1 && b <= 1 && (r !== 0 || g !== 0 || b !== 0) && (r < 1 || g < 1 || b < 1);
  const toByte = (v: number) =>
    Math.max(0, Math.min(255, Math.round(isUnit ? v * 255 : v)))
      .toString(16)
      .padStart(2, "0")
      .toUpperCase();
  return `${toByte(r)}${toByte(g)}${toByte(b)}`;
}

function mulMat(m1: number[], m2: number[]): number[] {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ];
}

function applyMat(m: number[], x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
}

function detectStyleFlags(fontName: string, style?: StyleInfo): { bold: boolean; italic: boolean; mono: boolean } {
  const combined = `${fontName} ${style?.fontFamily ?? ""}`.toLowerCase();
  return {
    bold: /\bbold\b|black|heavy|semibold|demibold|[-_,]bd\b|[-_,]b\b|bolditalic|boldoblique/.test(combined),
    italic: /italic|oblique|slant|[-_,]it\b/.test(combined),
    mono: /mono|courier|consolas|menlo|dejavusansmono|liberationmono|inconsolata|jetbrains|fira\s*code|\bcode\b/.test(combined),
  };
}

/** Map a raw PDF font name (e.g. `BCDEEE+Aptos,Bold` or `TimesNewRomanPSMT`) to a clean Word font family. */
export function normalizePdfFontFamily(fontName: string, style?: StyleInfo, mono = false): string {
  if (mono) {
    const low = fontName.toLowerCase();
    if (low.includes("courier")) return "Courier New";
    return "Consolas";
  }

  // Strip 6-letter PDF subset prefix like `BCDEEE+`
  let base = fontName.replace(/^[A-Z]{6}\+/, "").trim();
  // Strip PostScript style suffixes
  base = base
    .replace(/[-_,](BoldItalic|BoldOblique|Bold|Italic|Oblique|Regular|Medium|Light|Semibold|SemiBold|Demibold|DemiBold|Black|Heavy|Narrow|Condensed|Roman|MT|PSMT|PS|Std|Pro|Display|Text).*$/i, "")
    .replace(/PSMT$|MT$/i, "")
    .trim();

  const key = base.toLowerCase().replace(/[\s_-]+/g, "");
  const map: Record<string, string> = {
    aptos: "Aptos",
    calibri: "Calibri",
    carlito: "Calibri",
    arial: "Arial",
    helvetica: "Arial",
    helveticaneue: "Arial",
    liberationsans: "Arial",
    dejavusans: "Segoe UI",
    segoeui: "Segoe UI",
    verdana: "Verdana",
    tahoma: "Tahoma",
    trebuchetms: "Trebuchet MS",
    cambria: "Cambria",
    caladea: "Cambria",
    georgia: "Georgia",
    timesnewroman: "Times New Roman",
    times: "Times New Roman",
    liberationserif: "Times New Roman",
    dejavuserif: "Georgia",
    garamond: "Garamond",
    palatino: "Palatino Linotype",
    consolas: "Consolas",
    couriernew: "Courier New",
    courier: "Courier New",
    inter: "Calibri",
    roboto: "Calibri",
    opensans: "Calibri",
    lato: "Calibri",
  };
  if (map[key]) return map[key];

  const fallback = (style?.fontFamily || "").toLowerCase();
  if (fallback.includes("monospace")) return "Consolas";
  if (fallback.includes("serif") && !fallback.includes("sans")) return "Times New Roman";
  // Insert spaces before capitals if camel-cased (e.g. "CenturyGothic" -> "Century Gothic"), else Calibri
  if (base && /^[A-Za-z][A-Za-z0-9 ]{2,28}$/.test(base) && !/^g_d\d+_f\d+$/i.test(base)) {
    return base.replace(/([a-z])([A-Z])/g, "$1 $2");
  }
  return "Calibri";
}

type OpTextColor = {
  x: number;
  y: number;
  color: string;
};

type ExtractedGraphics = {
  textColors: OpTextColor[];
  rects: PdfRectBox[];
  rules: PdfRuleLine[];
};

function computePathMinMax(
  ops: number[],
  coords: number[],
  OPS: Record<string, number>,
): [number, number, number, number] | null {
  if (!ops || !coords || coords.length === 0) return null;
  let minX = Infinity;
  let maxX = -Infinity;
  let minY = Infinity;
  let maxY = -Infinity;
  const addPt = (x: number, y: number) => {
    if (x < minX) minX = x;
    if (x > maxX) maxX = x;
    if (y < minY) minY = y;
    if (y > maxY) maxY = y;
  };
  let j = 0;
  for (let i = 0; i < ops.length; i++) {
    const op = ops[i];
    if (op === OPS.moveTo || op === OPS.lineTo) {
      addPt(coords[j], coords[j + 1]);
      j += 2;
    } else if (op === OPS.curveTo) {
      addPt(coords[j], coords[j + 1]);
      addPt(coords[j + 2], coords[j + 3]);
      addPt(coords[j + 4], coords[j + 5]);
      j += 6;
    } else if (op === OPS.curveTo2 || op === OPS.curveTo3) {
      addPt(coords[j], coords[j + 1]);
      addPt(coords[j + 2], coords[j + 3]);
      j += 4;
    } else if (op === OPS.rectangle) {
      const rx = coords[j];
      const ry = coords[j + 1];
      const rw = coords[j + 2];
      const rh = coords[j + 3];
      addPt(rx, ry);
      addPt(rx + rw, ry + rh);
      j += 4;
    }
  }
  return Number.isFinite(minX) ? [minX, maxX, minY, maxY] : null;
}

function extractPageGraphics(
  opList: { fnArray: number[]; argsArray: unknown[][] },
  OPS: Record<string, number>,
  pageWidthPt: number,
  pageHeightPt: number,
): ExtractedGraphics {
  type GState = {
    ctm: number[];
    fill: string;
    stroke: string;
    lineWidth: number;
  };

  const stack: GState[] = [];
  let state: GState = {
    ctm: [1, 0, 0, 1, 0, 0],
    fill: "000000",
    stroke: "000000",
    lineWidth: 1,
  };
  let tm = [1, 0, 0, 1, 0, 0];
  let tlm = [1, 0, 0, 1, 0, 0];
  let leading = 0;
  let lastPath: unknown[] | null = null;

  const textColors: OpTextColor[] = [];
  const rects: PdfRectBox[] = [];
  const rules: PdfRuleLine[] = [];

  for (let i = 0; i < opList.fnArray.length; i++) {
    const fn = opList.fnArray[i];
    const args = opList.argsArray[i] as number[];

    if (fn === OPS.save) {
      stack.push({ ...state, ctm: [...state.ctm] });
    } else if (fn === OPS.restore) {
      const popped = stack.pop();
      if (popped) state = popped;
    } else if (fn === OPS.transform && args && args.length >= 6) {
      state.ctm = mulMat(state.ctm, args);
    } else if (fn === OPS.setFillRGBColor && args && args.length >= 3) {
      state.fill = rgbToHex(Number(args[0]), Number(args[1]), Number(args[2]));
    } else if (fn === OPS.setFillGray && args && args.length >= 1) {
      const g = Math.round(Math.max(0, Math.min(1, Number(args[0]))) * 255);
      state.fill = rgbToHex(g, g, g);
    } else if (fn === OPS.setFillCMYKColor && args && args.length >= 4) {
      const [c, m, y, k] = args.map(Number);
      state.fill = rgbToHex(
        Math.round(255 * (1 - c) * (1 - k)),
        Math.round(255 * (1 - m) * (1 - k)),
        Math.round(255 * (1 - y) * (1 - k)),
      );
    } else if (fn === OPS.setStrokeRGBColor && args && args.length >= 3) {
      state.stroke = rgbToHex(Number(args[0]), Number(args[1]), Number(args[2]));
    } else if (fn === OPS.setStrokeGray && args && args.length >= 1) {
      const g = Math.round(Math.max(0, Math.min(1, Number(args[0]))) * 255);
      state.stroke = rgbToHex(g, g, g);
    } else if (fn === OPS.setStrokeCMYKColor && args && args.length >= 4) {
      const [c, m, y, k] = args.map(Number);
      state.stroke = rgbToHex(
        Math.round(255 * (1 - c) * (1 - k)),
        Math.round(255 * (1 - m) * (1 - k)),
        Math.round(255 * (1 - y) * (1 - k)),
      );
    } else if (fn === OPS.setLineWidth && args && args.length >= 1) {
      state.lineWidth = Number(args[0]) || 1;
    } else if (fn === OPS.beginText) {
      tm = [1, 0, 0, 1, 0, 0];
      tlm = [1, 0, 0, 1, 0, 0];
    } else if (fn === OPS.setTextMatrix && args && args.length >= 6) {
      tm = [...args];
      tlm = [...args];
    } else if (fn === OPS.moveText && args && args.length >= 2) {
      tlm = mulMat(tlm, [1, 0, 0, 1, args[0], args[1]]);
      tm = [...tlm];
    } else if (fn === OPS.setLeadingMoveText && args && args.length >= 2) {
      leading = -args[1];
      tlm = mulMat(tlm, [1, 0, 0, 1, args[0], args[1]]);
      tm = [...tlm];
    } else if (fn === OPS.setLeading && args && args.length >= 1) {
      leading = args[0];
    } else if (fn === OPS.nextLine) {
      tlm = mulMat(tlm, [1, 0, 0, 1, 0, -leading]);
      tm = [...tlm];
    } else if (
      fn === OPS.showText ||
      fn === OPS.showSpacedText ||
      fn === OPS.nextLineShowText ||
      fn === OPS.nextLineSetSpacingShowText
    ) {
      if (fn === OPS.nextLineShowText || fn === OPS.nextLineSetSpacingShowText) {
        tlm = mulMat(tlm, [1, 0, 0, 1, 0, -leading]);
        tm = [...tlm];
      }
      const m = mulMat(state.ctm, tm);
      textColors.push({ x: m[4], y: m[5], color: state.fill });
    } else if (fn === OPS.constructPath) {
      lastPath = args as unknown[];
    } else if (
      fn === OPS.fill ||
      fn === OPS.eoFill ||
      fn === OPS.stroke ||
      fn === OPS.closeStroke ||
      fn === OPS.fillStroke ||
      fn === OPS.eoFillStroke ||
      fn === OPS.closeFillStroke ||
      fn === OPS.closeEOFillStroke
    ) {
      if (lastPath) {
        const minMax =
          (lastPath[2] as number[] | null | undefined) ||
          computePathMinMax(lastPath[0] as number[], lastPath[1] as number[], OPS);
        if (minMax && minMax.length >= 4) {
          const [minX, maxX, minY, maxY] = minMax;
          const [ax, ay] = applyMat(state.ctm, minX, minY);
          const [bx, by] = applyMat(state.ctm, maxX, maxY);
          const lx = Math.min(ax, bx);
          const rx = Math.max(ax, bx);
          const botY = Math.min(ay, by);
          const topY = Math.max(ay, by);
          const w = rx - lx;
          const h = topY - botY;
          const isFullPage = w > pageWidthPt * 0.92 && h > pageHeightPt * 0.92;
          const isStrokeOnly = fn === OPS.stroke || fn === OPS.closeStroke;
          const isFill = !isStrokeOnly;
          const isStroke =
            isStrokeOnly ||
            fn === OPS.fillStroke ||
            fn === OPS.eoFillStroke ||
            fn === OPS.closeFillStroke ||
            fn === OPS.closeEOFillStroke;

          if (!isFullPage) {
            const col = isStrokeOnly ? state.stroke : state.fill;
            if (h <= 4.5 && w >= 20) {
              if (col !== "FFFFFF") {
                rules.push({
                  dir: "H",
                  x1: lx,
                  x2: rx,
                  y1: (botY + topY) / 2,
                  y2: (botY + topY) / 2,
                  thickness: Math.max(0.5, isStrokeOnly ? state.lineWidth : h),
                  color: col,
                });
              }
            } else if (w <= 4.5 && h >= 8) {
              if (col !== "FFFFFF") {
                rules.push({
                  dir: "V",
                  x1: (lx + rx) / 2,
                  x2: (lx + rx) / 2,
                  y1: botY,
                  y2: topY,
                  thickness: Math.max(0.5, isStrokeOnly ? state.lineWidth : w),
                  color: col,
                });
              }
            } else if (w >= 16 && h >= 8) {
              if (isFill && state.fill !== "FFFFFF") {
                rects.push({ x1: lx, x2: rx, y1: botY, y2: topY, color: state.fill });
              }
              if (isStroke && state.stroke !== "FFFFFF") {
                const t = Math.max(0.5, state.lineWidth);
                rules.push(
                  { dir: "H", x1: lx, x2: rx, y1: topY, y2: topY, thickness: t, color: state.stroke },
                  { dir: "H", x1: lx, x2: rx, y1: botY, y2: botY, thickness: t, color: state.stroke },
                  { dir: "V", x1: lx, x2: lx, y1: botY, y2: topY, thickness: t, color: state.stroke },
                  { dir: "V", x1: rx, x2: rx, y1: botY, y2: topY, thickness: t, color: state.stroke },
                );
              }
            }
          }
        }
      }
      lastPath = null;
    } else if (fn === OPS.endPath) {
      lastPath = null;
    }
  }

  return { textColors, rects, rules };
}

function matchItemColor(x: number, y: number, textColors: OpTextColor[]): string {
  if (textColors.length === 0) return "000000";
  let bestColor = "000000";
  let bestDist = Infinity;
  for (let i = 0; i < textColors.length; i++) {
    const tc = textColors[i];
    const dy = Math.abs(tc.y - y);
    if (dy > 4) continue;
    const dx = Math.abs(tc.x - x);
    // Prefer exact origin match, then same-line nearby op to the left
    const penalty = tc.x > x + 4 ? dx * 3 : dx;
    const dist = dy * 10 + penalty;
    if (dist < bestDist) {
      bestDist = dist;
      bestColor = tc.color;
    }
  }
  return bestDist < 120 ? bestColor : "000000";
}

function buildLineFromItems(
  items: RawTextItem[],
  minPageX: number,
): { text: string; runs: PdfRun[]; x: number; rightX: number; fontSize: number; indentPt: number } {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  const first = sorted[0];
  const avgFontSize = sorted.reduce((acc, it) => acc + it.fontSize, 0) / sorted.length;
  const indentPt = Math.max(0, first.x - minPageX);

  const runs: PdfRun[] = [];
  const textParts: string[] = [];

  if (indentPt > avgFontSize * 0.9) {
    const spaces = Math.min(Math.round(indentPt / (avgFontSize * 0.48)), 24);
    if (spaces > 0) {
      const pad = " ".repeat(spaces);
      textParts.push(pad);
      runs.push({
        text: pad,
        bold: first.bold,
        italic: first.italic,
        mono: first.mono,
        fontSize: first.fontSize,
        fontFamily: first.fontFamily,
        color: first.color,
      });
    }
  }

  let prevEnd = first.x;
  let prevEndedWithSpace = false;

  for (let i = 0; i < sorted.length; i++) {
    const item = sorted[i];
    const str = item.str;
    if (!str) continue;

    let separator = "";
    if (i > 0) {
      const gap = item.x - prevEnd;
      const charSize = Math.max(6, Math.min(item.fontSize, sorted[i - 1].fontSize));
      const startsWithSpace = /^\s/.test(str);

      if (gap > charSize * 1.4) {
        const extraSpaces = Math.max(2, Math.min(Math.round(gap / (charSize * 0.5)), 8));
        separator = " ".repeat(extraSpaces);
      } else if (!prevEndedWithSpace && !startsWithSpace && gap > charSize * 0.16) {
        separator = " ";
      }
    }

    const chunk = separator + str;
    textParts.push(chunk);

    const lastRun = runs[runs.length - 1];
    if (
      lastRun &&
      lastRun.bold === item.bold &&
      lastRun.italic === item.italic &&
      lastRun.mono === item.mono &&
      lastRun.fontFamily === item.fontFamily &&
      lastRun.color === item.color &&
      Math.abs(lastRun.fontSize - item.fontSize) < 0.8
    ) {
      lastRun.text += chunk;
    } else {
      runs.push({
        text: chunk,
        bold: item.bold,
        italic: item.italic,
        mono: item.mono,
        fontSize: item.fontSize,
        fontFamily: item.fontFamily,
        color: item.color,
      });
    }

    prevEnd = Math.max(prevEnd, item.x + Math.max(item.width, 0));
    prevEndedWithSpace = /\s$/.test(str);
  }

  return {
    text: textParts.join("").replace(/\s+$/, ""),
    runs,
    x: first.x,
    rightX: prevEnd,
    fontSize: avgFontSize,
    indentPt,
  };
}

function groupIntoStructuredLines(items: RawTextItem[]): PdfLine[] {
  const visible = items.filter((it) => it.str.trim() !== "");
  if (visible.length === 0) return [];

  const minPageX = visible.reduce((min, it) => Math.min(min, it.x), Infinity);
  const sorted = [...visible].sort((a, b) => b.y - a.y || a.x - b.x);

  const buckets: { y: number; fontSize: number; items: RawTextItem[] }[] = [];
  for (const item of sorted) {
    const tol = Math.max(2, Math.min(item.fontSize, 14) * 0.45);
    const bucket = buckets.find((b) => Math.abs(b.y - item.y) <= Math.max(tol, b.fontSize * 0.35));
    if (bucket) {
      bucket.items.push(item);
    } else {
      buckets.push({ y: item.y, fontSize: item.fontSize, items: [item] });
    }
  }

  const lines: PdfLine[] = [];
  for (let i = 0; i < buckets.length; i++) {
    const b = buckets[i];
    const built = buildLineFromItems(b.items, minPageX);
    if (!built.text.trim()) continue;
    const prev = lines[lines.length - 1];
    const spaceBefore = prev ? prev.y - b.y > Math.max(prev.fontSize, built.fontSize) * 1.55 : false;
    lines.push({
      text: built.text,
      runs: built.runs,
      x: built.x,
      rightX: built.rightX,
      y: b.y,
      fontSize: built.fontSize,
      indentPt: built.indentPt,
      spaceBefore,
    });
  }
  return lines;
}

/**
 * Extract rich per-page layout data (text runs with RGB colors & font families,
 * filled shading rectangles, horizontal/vertical border rules, and page dimensions).
 */
export async function extractPdfRichPages(file: File): Promise<PdfRichPage[]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;
  const data = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data }).promise;
  const OPS = pdfjs.OPS as unknown as Record<string, number>;

  const pages: PdfRichPage[] = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const vp = page.getViewport({ scale: 1 });
    const content = await page.getTextContent();

    let graphics: ExtractedGraphics = { textColors: [], rects: [], rules: [] };
    try {
      const opList = await page.getOperatorList();
      graphics = extractPageGraphics(opList, OPS, vp.width, vp.height);
    } catch {
      // Operator list is optional — fall back to plain black text without shapes.
    }

    const styles = (content.styles ?? {}) as Record<string, StyleInfo>;
    const items: PdfRichItem[] = [];
    for (const raw of content.items) {
      if (!("str" in raw) || !("transform" in raw)) continue;
      const item = raw as { str: string; transform: number[]; width?: number; height?: number; fontName?: string };
      if (!item.str) continue;
      const t = item.transform;
      const fontSize = Math.max(6, Math.hypot(t[2], t[3]) || Math.hypot(t[0], t[1]) || item.height || 10);
      const fontName = item.fontName ?? "";
      let realFontName = fontName;
      try {
        if (fontName && page.commonObjs.has(fontName)) {
          const obj = page.commonObjs.get(fontName) as { name?: string } | null;
          if (obj?.name) realFontName = obj.name;
        }
      } catch {
        // Ignore unresolved commonObjs entry.
      }
      const flags = detectStyleFlags(realFontName, styles[fontName]);
      const fontFamily = normalizePdfFontFamily(realFontName, styles[fontName], flags.mono);
      const color = matchItemColor(t[4], t[5], graphics.textColors);

      items.push({
        str: item.str,
        x: t[4],
        y: t[5],
        width: item.width ?? 0,
        fontSize,
        fontName: realFontName,
        fontFamily,
        ...flags,
        color,
      });
    }

    pages.push({
      pageNumber: i,
      widthPt: vp.width,
      heightPt: vp.height,
      items,
      rects: graphics.rects,
      rules: graphics.rules,
    });
  }
  return pages;
}

/** Extract structured lines with font and position info per page. */
export async function extractPdfStructuredPages(file: File): Promise<PdfLine[][]> {
  const richPages = await extractPdfRichPages(file);
  return richPages.map((p) => groupIntoStructuredLines(p.items));
}

function mergePageRulesForText(rules: PdfRuleLine[]): PdfRuleLine[] {
  const hRules = rules.filter((r) => r.dir === "H").sort((a, b) => b.y1 - a.y1 || a.x1 - b.x1);
  const vRules = rules.filter((r) => r.dir === "V").sort((a, b) => a.x1 - b.x1 || a.y1 - b.y1);
  const mergedH: PdfRuleLine[] = [];
  for (const r of hRules) {
    const prev = mergedH[mergedH.length - 1];
    if (prev && Math.abs(prev.y1 - r.y1) <= 2.2 && r.x1 <= prev.x2 + 4) {
      prev.x2 = Math.max(prev.x2, r.x2);
    } else {
      mergedH.push({ ...r });
    }
  }
  const mergedV: PdfRuleLine[] = [];
  for (const r of vRules) {
    const prev = mergedV[mergedV.length - 1];
    if (prev && Math.abs(prev.x1 - r.x1) <= 2.2 && r.y1 <= prev.y2 + 4) {
      prev.y2 = Math.max(prev.y2, r.y2);
    } else {
      mergedV.push({ ...r });
    }
  }
  return [...mergedH, ...mergedV];
}

function clusterNums(vals: number[], tol: number): number[] {
  if (vals.length === 0) return [];
  const sorted = [...vals].sort((a, b) => a - b);
  const groups: number[][] = [[sorted[0]]];
  for (let i = 1; i < sorted.length; i++) {
    const g = groups[groups.length - 1];
    if (sorted[i] - g[g.length - 1] <= tol) g.push(sorted[i]);
    else groups.push([sorted[i]]);
  }
  return groups.map((g) => g.reduce((a, b) => a + b, 0) / g.length);
}

function joinRichItems(items: PdfRichItem[], preserveMonoGaps = false): string {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  let out = "";
  let prevEnd = sorted[0]?.x ?? 0;
  let prevSpace = false;
  for (let i = 0; i < sorted.length; i++) {
    const it = sorted[i];
    if (!it.str) continue;
    if (i > 0) {
      const gap = it.x - prevEnd;
      const charSize = Math.max(6, Math.min(it.fontSize, sorted[i - 1].fontSize));
      const startsSpace = /^\s/.test(it.str);
      if (preserveMonoGaps && gap > charSize * 0.65) {
        const n = Math.max(1, Math.min(Math.round(gap / (charSize * 0.52)), 12));
        out += " ".repeat(n);
      } else if (!prevSpace && !startsSpace && gap > charSize * 0.16) {
        out += " ";
      }
    }
    out += it.str;
    prevEnd = Math.max(prevEnd, it.x + Math.max(it.width, 0));
    prevSpace = /\s$/.test(it.str);
  }
  return out.trim();
}

function formatRichPageAsCleanLines(page: PdfRichPage): string[] {
  const visible = page.items.filter((it) => it.str.trim() !== "");
  if (visible.length === 0) return [];

  // Bucket into visual lines
  const sorted = [...visible].sort((a, b) => b.y - a.y || a.x - b.x);
  type VLine = { idx: number; y: number; x: number; rightX: number; fontSize: number; items: PdfRichItem[]; isMono: boolean };
  const buckets: { y: number; fontSize: number; items: PdfRichItem[] }[] = [];
  for (const it of sorted) {
    const tol = Math.max(2, Math.min(it.fontSize, 14) * 0.42);
    const b = buckets.find((bk) => Math.abs(bk.y - it.y) <= Math.max(tol, bk.fontSize * 0.32));
    if (b) b.items.push(it);
    else buckets.push({ y: it.y, fontSize: it.fontSize, items: [it] });
  }
  buckets.sort((a, b) => b.y - a.y);

  const lines: VLine[] = [];
  for (const b of buckets) {
    const items = [...b.items].sort((a, b2) => a.x - b2.x);
    const rightX = items.reduce((m, it) => Math.max(m, it.x + Math.max(it.width, 0)), items[0].x);
    const avgFs = items.reduce((s, it) => s + it.fontSize, 0) / items.length;
    const isMono = items.every((it) => it.mono || !it.str.trim());
    lines.push({ idx: lines.length, y: b.y, x: items[0].x, rightX, fontSize: avgFs, items, isMono });
  }

  const minPageX = lines.reduce((m, l) => Math.min(m, l.x), Infinity);
  const maxPageX = lines.reduce((m, l) => Math.max(m, l.rightX), 0);
  const contentW = Math.max(200, maxPageX - minPageX);

  // Deduplicate inner paragraph-line rects (Word PDFs draw per-line shading rects inside cell rects).
  const outerRects = [...page.rects]
    .sort((a, b) => (b.x2 - b.x1) * (b.y2 - b.y1) - (a.x2 - a.x1) * (a.y2 - a.y1))
    .reduce<PdfRectBox[]>((kept, r) => {
      const inside = kept.some(
        (k) => r.x1 >= k.x1 - 1.5 && r.x2 <= k.x2 + 1.5 && r.y1 >= k.y1 - 1.5 && r.y2 <= k.y2 + 1.5,
      );
      if (!inside) kept.push(r);
      return kept;
    }, []);

  // Detect bordered/shaded multi-column tables so vertically centered cells never split wrapped sentences.
  const rules = mergePageRulesForText(page.rules);
  const hRules = rules.filter((r) => r.dir === "H" && r.x2 - r.x1 >= Math.min(120, contentW * 0.35));
  const vRules = rules.filter((r) => r.dir === "V" && r.y2 - r.y1 >= 14);

  type GInt = { y1: number; y2: number; x1: number; x2: number; hasV: boolean };
  const gItems: GInt[] = [];
  for (const h of hRules) gItems.push({ y1: h.y1 - 1, y2: h.y1 + 1, x1: h.x1, x2: h.x2, hasV: false });
  for (const v of vRules) gItems.push({ y1: v.y1, y2: v.y2, x1: v.x1, x2: v.x2, hasV: true });
  for (const r of outerRects) {
    // Only include multi-column cell rects (not single full-width callout boxes) as table seeds
    if (r.x2 - r.x1 >= 30 && r.x2 - r.x1 < contentW * 0.92 && r.y2 - r.y1 >= 9) {
      gItems.push({ y1: r.y1, y2: r.y2, x1: r.x1, x2: r.x2, hasV: false });
    }
  }
  gItems.sort((a, b) => b.y2 - a.y2);

  // Use 6.5pt vertical tolerance for bordered grid tables (bridges 4pt cell padding borders
  // without merging separate callout boxes 10+pt away), and 18pt for borderless shaded-row tables.
  const clusters: GInt[] = [];
  for (const gi of gItems) {
    const match = clusters.find((c) => {
      const bridge = c.hasV || gi.hasV ? 6.5 : 18;
      const yTouch = gi.y2 >= c.y1 - bridge && gi.y1 <= c.y2 + bridge;
      if (!yTouch) return false;
      const giW = gi.x2 - gi.x1;
      const cW = c.x2 - c.x1;
      if (giW < 5) return gi.x1 >= c.x1 - 6 && gi.x1 <= c.x2 + 6;
      if (cW < 5) return c.x1 >= gi.x1 - 6 && c.x1 <= gi.x2 + 6;
      return Math.min(c.x2, gi.x2) - Math.max(c.x1, gi.x1) >= 20;
    });
    if (match) {
      match.y1 = Math.min(match.y1, gi.y1);
      match.y2 = Math.max(match.y2, gi.y2);
      match.x1 = Math.min(match.x1, gi.x1);
      match.x2 = Math.max(match.x2, gi.x2);
      match.hasV = match.hasV || gi.hasV;
    } else {
      clusters.push({ ...gi });
    }
  }

  type TextBlock = { topY: number; bottomY: number; fontSize: number; textLines: string[]; isTable: boolean };
  const blocks: TextBlock[] = [];
  const consumed = new Set<number>();

  for (const cl of clusters) {
    const clLines = lines.filter((l) => l.y >= cl.y1 - 4 && l.y <= cl.y2 + 4 && l.x >= cl.x1 - 12 && l.rightX <= cl.x2 + 12);
    if (clLines.length < 2) continue;

    const clRects = outerRects.filter((r) => r.y2 >= cl.y1 - 3 && r.y1 <= cl.y2 + 3 && r.x2 >= cl.x1 - 3 && r.x1 <= cl.x2 + 3);
    const clVRules = vRules.filter((v) => v.y2 >= cl.y1 - 3 && v.y1 <= cl.y2 + 3 && v.x1 >= cl.x1 - 3 && v.x1 <= cl.x2 + 3);
    const clHRules = hRules.filter((h) => h.y1 >= cl.y1 - 3 && h.y1 <= cl.y2 + 3 && h.x2 >= cl.x1 - 3 && h.x1 <= cl.x2 + 3);

    const colRaw: number[] = [cl.x1, cl.x2];
    for (const v of clVRules) colRaw.push(v.x1);
    for (const r of clRects) {
      if (r.x2 - r.x1 < (cl.x2 - cl.x1) * 0.92) colRaw.push(r.x1, r.x2);
    }
    const colEdges = clusterNums(colRaw, 6);
    if (colEdges.length < 3) continue; // Needs >= 2 columns to be a multi-column table

    // Row boundaries: prefer full-width horizontal grid borders when present (never inner line rects!).
    const fullHRules = clHRules.filter((h) => h.x2 - h.x1 >= (cl.x2 - cl.x1) * 0.7);
    const rowRaw: number[] = [cl.y1, cl.y2];
    for (const h of fullHRules) rowRaw.push(h.y1);
    // Only add rect Y-edges if horizontal rules didn't already separate all rows (e.g. borderless alternating-row tables).
    if (fullHRules.length < 4) {
      for (const r of clRects) rowRaw.push(r.y1, r.y2);
    }
    const rowEdges = clusterNums(rowRaw, 5.5).sort((a, b) => b - a);
    if (rowEdges.length < 3) continue;

    const numCols = colEdges.length - 1;
    const rowTextLines: string[] = [];
    const hitIds: number[] = [];

    for (let r = 0; r < rowEdges.length - 1; r++) {
      const topY = rowEdges[r];
      const botY = rowEdges[r + 1];
      if (topY - botY < 6) continue;
      const rLines = clLines.filter((l) => l.y <= topY + 2 && l.y >= botY - 2);
      if (rLines.length === 0) continue;

      const cellTexts: string[] = Array.from({ length: numCols }, () => "");
      for (const rl of rLines) {
        hitIds.push(rl.idx);
        const bucketsPerCol: PdfRichItem[][] = Array.from({ length: numCols }, () => []);
        for (const it of rl.items) {
          const px = it.x + Math.min(it.width * 0.25, 8);
          let ci = numCols - 1;
          for (let c = 0; c < numCols; c++) {
            if (px < colEdges[c + 1] - 1) {
              ci = c;
              break;
            }
          }
          bucketsPerCol[ci].push(it);
        }
        for (let c = 0; c < numCols; c++) {
          if (bucketsPerCol[c].length === 0) continue;
          const seg = joinRichItems(bucketsPerCol[c]);
          if (!seg) continue;
          if (!cellTexts[c]) cellTexts[c] = seg;
          else if (cellTexts[c].endsWith("-")) cellTexts[c] += seg;
          else cellTexts[c] += ` ${seg}`;
        }
      }
      const nonEmpty = cellTexts.map((t) => t.trim()).filter(Boolean);
      if (nonEmpty.length > 0) {
        rowTextLines.push(nonEmpty.join("  |  "));
      }
    }

    if (rowTextLines.length >= 2 && hitIds.length >= 2) {
      hitIds.forEach((id) => consumed.add(id));
      blocks.push({
        topY: cl.y2,
        bottomY: cl.y1,
        fontSize: clLines[0].fontSize,
        textLines: rowTextLines,
        isTable: true,
      });
    }
  }

  // Remaining non-table lines: keep clean indentation for monospace & genuine nested indents,
  // but strip artificial 20+ space padding from centered titles, headers, and footers.
  for (const l of lines) {
    if (consumed.has(l.idx)) continue;
    const text = joinRichItems(l.items, l.isMono);
    if (!text) continue;

    const lineW = l.rightX - l.x;
    const centerDiff = Math.abs((l.x + l.rightX) / 2 - page.widthPt / 2);
    const isCentered = !l.isMono && lineW < contentW * 0.85 && centerDiff <= 14 && l.x > minPageX + 12;
    const isRightAligned = !l.isMono && lineW < contentW * 0.7 && Math.abs(l.rightX - maxPageX) <= 10 && l.x > minPageX + 40;

    let prefix = "";
    if (!isCentered && !isRightAligned) {
      const indentPt = Math.max(0, l.x - minPageX);
      if (l.isMono && indentPt > 4) {
        prefix = " ".repeat(Math.min(Math.round(indentPt / (l.fontSize * 0.52)), 16));
      } else if (!l.isMono && indentPt >= 10 && indentPt <= 48) {
        prefix = "  ";
      }
    }

    blocks.push({
      topY: l.y + l.fontSize * 0.8,
      bottomY: l.y - l.fontSize * 0.2,
      fontSize: l.fontSize,
      textLines: [prefix + text],
      isTable: false,
    });
  }

  blocks.sort((a, b) => b.topY - a.topY);

  const out: string[] = [];
  let prevBlock: TextBlock | null = null;
  for (const blk of blocks) {
    if (prevBlock) {
      const gap = prevBlock.bottomY - blk.topY;
      const needsBlank =
        blk.isTable ||
        prevBlock.isTable ||
        gap > Math.max(prevBlock.fontSize, blk.fontSize) * 0.85;
      if (needsBlank && out.length > 0 && out[out.length - 1] !== "") {
        out.push("");
      }
    }
    out.push(...blk.textLines);
    prevBlock = blk;
  }
  return out;
}

/** Extract text as pages of lines: pages[i] is the list of cleanly ordered lines on page i. */
export async function extractPdfPages(file: File): Promise<string[][]> {
  const richPages = await extractPdfRichPages(file);
  return richPages.map((p) => formatRichPageAsCleanLines(p));
}

/** Extract all text from a PDF file, in the browser. Lines kept as lines, pages separated by a blank line. */
export async function extractPdfText(file: File): Promise<string> {
  const pages = await extractPdfPages(file);
  return pages
    .filter((lines) => lines.length > 0)
    .map((lines) => lines.join("\n"))
    .join("\n\n");
}
