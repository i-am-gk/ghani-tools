/**
 * Faithful browser-side Excel (.xlsx / .xls / .csv) renderer for Excel to PDF.
 *
 * For .xlsx files, parses OOXML directly via JSZip (theme colors, styles.xml
 * fonts/fills/borders/alignments, mergeCells, exact column widths & row heights,
 * Print_Area, Print_Titles, pageSetup/pageMargins, fitToPage, embedded charts
 * and images) while using SheetJS for cached formatted cell display values.
 *
 * Renders exact page-sized <section class="xlsx-page"> elements so live Preview,
 * Download PDF (html2canvas + selectable text layer), and Print / Save as PDF
 * match Microsoft Excel's own Save-as-PDF output 1-to-1.
 */

import type * as XLSXTypes from "xlsx";

const PAPER_SIZES_PT: Record<number, [number, number]> = {
  1: [612, 792], // Letter
  5: [612, 1008], // Legal
  8: [841.89, 1190.55], // A3
  9: [595.28, 841.89], // A4
  11: [419.53, 595.28], // A5
};

// Standard Excel legacy indexed palette (ECMA-376 §18.8.27)
const INDEXED_COLORS: Record<number, string> = {
  0: "#000000", 1: "#FFFFFF", 2: "#FF0000", 3: "#00FF00", 4: "#0000FF", 5: "#FFFF00", 6: "#FF00FF", 7: "#00FFFF",
  8: "#000000", 9: "#FFFFFF", 10: "#FF0000", 11: "#00FF00", 12: "#0000FF", 13: "#FFFF00", 14: "#FF00FF", 15: "#00FFFF",
  16: "#800000", 17: "#008000", 18: "#000080", 19: "#808000", 20: "#800080", 21: "#008080", 22: "#C0C0C0", 23: "#808080",
  24: "#9999FF", 25: "#993366", 26: "#FFFFCC", 27: "#CCFFFF", 28: "#660066", 29: "#FF8080", 30: "#0066CC", 31: "#CCCCFF",
  32: "#000080", 33: "#FF00FF", 34: "#FFFF00", 35: "#00FFFF", 36: "#800080", 37: "#800000", 38: "#008080", 39: "#0000FF",
  40: "#00CCFF", 41: "#CCFFFF", 42: "#CCFFCC", 43: "#FFFF99", 44: "#99CCFF", 45: "#FF99CC", 46: "#CC99FF", 47: "#FFCC99",
  48: "#3366FF", 49: "#33CCCC", 50: "#99CC00", 51: "#FFCC00", 52: "#FF9900", 53: "#FF6600", 54: "#666699", 55: "#969696",
  56: "#003366", 57: "#339966", 58: "#003300", 59: "#333300", 60: "#993300", 61: "#993366", 62: "#333399", 63: "#333333",
  64: "#000000", 65: "#FFFFFF",
};

const DEFAULT_THEME_COLORS = [
  "#FFFFFF", // 0: lt1
  "#000000", // 1: dk1
  "#E7E6E6", // 2: lt2
  "#44546A", // 3: dk2
  "#4472C4", // 4: accent1
  "#ED7D31", // 5: accent2
  "#A5A5A5", // 6: accent3
  "#FFC000", // 7: accent4
  "#5B9BD5", // 8: accent5
  "#70AD47", // 9: accent6
];

type BorderSide = {
  style: string;
  color: string;
};

type CellBorder = {
  top?: BorderSide;
  right?: BorderSide;
  bottom?: BorderSide;
  left?: BorderSide;
};

type CellFont = {
  name: string;
  sizePt: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  color: string;
};

type CellAlign = {
  horizontal?: string;
  vertical?: string;
  wrapText: boolean;
  indent: number;
};

type CellXf = {
  fontId: number;
  fillId: number;
  borderId: number;
  align: CellAlign;
};

type RichRun = {
  text: string;
  font?: Partial<CellFont>;
};

type ParsedStyles = {
  fonts: CellFont[];
  fills: (string | null)[];
  borders: CellBorder[];
  xfs: CellXf[];
};

type MergeRange = {
  r1: number; // 0-based
  c1: number;
  r2: number;
  c2: number;
};

type ChartSeries = {
  name: string;
  categories: string[];
  values: number[];
  fillColor: string;
  strokeColor: string;
};

type ParsedChart = {
  kind: "bar" | "line" | "pie";
  barDir: "col" | "bar";
  grouping: "clustered" | "stacked";
  title: string;
  yAxisTitle: string;
  yMin?: number;
  yMax?: number;
  yMajorUnit?: number;
  showLegend: boolean;
  series: ChartSeries[];
};

type SheetOverlay = {
  fromCol: number;
  fromColOffPt: number;
  fromRow: number;
  fromRowOffPt: number;
  toCol?: number;
  toColOffPt?: number;
  toRow?: number;
  toRowOffPt?: number;
  widthPt?: number;
  heightPt?: number;
  chart?: ParsedChart;
  imageDataUrl?: string;
};

type ParsedSheet = {
  name: string;
  r1: number;
  c1: number;
  r2: number;
  c2: number;
  colWidthsPt: number[]; // indexed by 0-based absolute col
  rowHeightsPt: Map<number, number>; // 0-based row -> pt
  defaultRowHeightPt: number;
  merges: MergeRange[];
  cellStyleIdx: Map<string, number>; // "r,c" -> xf idx
  cellValues: Map<string, string>; // "r,c" -> display text
  cellRichRuns: Map<string, RichRun[]>; // "r,c" -> rich text runs
  cellIsNumeric: Set<string>;
  styles: ParsedStyles;
  pageWidthPt: number;
  pageHeightPt: number;
  marginLeftPt: number;
  marginRightPt: number;
  marginTopPt: number;
  marginBottomPt: number;
  fitToPage: boolean;
  fitToWidth: number;
  fitToHeight: number;
  pageScalePct: number;
  showGridLines: boolean;
  printTitleRows?: [number, number]; // 0-based [startRow, endRow]
  frozenRows: number;
  overlays: SheetOverlay[];
};

export type RenderedWorkbookInfo = {
  sheetCount: number;
  pageCount: number;
  rowCount: number;
};

function colLettersToIndex(letters: string): number {
  let idx = 0;
  for (let i = 0; i < letters.length; i++) {
    idx = idx * 26 + (letters.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function indexToColLetters(col: number): string {
  let n = col + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

function parseCellRef(ref: string): { r: number; c: number } | null {
  const m = ref.replace(/\$/g, "").match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return { r: parseInt(m[2], 10) - 1, c: colLettersToIndex(m[1].toUpperCase()) };
}

function parseRangeRef(ref: string): MergeRange | null {
  const parts = ref.split(":");
  const a = parseCellRef(parts[0]);
  const b = parts[1] ? parseCellRef(parts[1]) : a;
  if (!a || !b) return null;
  return {
    r1: Math.min(a.r, b.r),
    c1: Math.min(a.c, b.c),
    r2: Math.max(a.r, b.r),
    c2: Math.max(a.c, b.c),
  };
}

function applyTint(hex: string, tint: number): string {
  const clean = hex.replace("#", "");
  if (clean.length !== 6 || !Number.isFinite(tint) || tint === 0) return hex;
  const r = parseInt(clean.slice(0, 2), 16) / 255;
  const g = parseInt(clean.slice(2, 4), 16) / 255;
  const b = parseInt(clean.slice(4, 6), 16) / 255;

  const max = Math.max(r, g, b);
  const min = Math.min(r, g, b);
  let h = 0;
  let s = 0;
  let l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
    else if (max === g) h = ((b - r) / d + 2) / 6;
    else h = ((r - g) / d + 4) / 6;
  }
  l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
  l = Math.max(0, Math.min(1, l));

  const hue2rgb = (p: number, q: number, t: number) => {
    let tt = t;
    if (tt < 0) tt += 1;
    if (tt > 1) tt -= 1;
    if (tt < 1 / 6) return p + (q - p) * 6 * tt;
    if (tt < 1 / 2) return q;
    if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
    return p;
  };
  let nr = l;
  let ng = l;
  let nb = l;
  if (s !== 0) {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    nr = hue2rgb(p, q, h + 1 / 3);
    ng = hue2rgb(p, q, h);
    nb = hue2rgb(p, q, h - 1 / 3);
  }
  const to2 = (v: number) => Math.round(v * 255).toString(16).padStart(2, "0").toUpperCase();
  return `#${to2(nr)}${to2(ng)}${to2(nb)}`;
}

function resolveColor(el: Element | null | undefined, themeColors: string[], fallback: string | null = null): string | null {
  if (!el) return fallback;
  const rgb = el.getAttribute("rgb");
  const tintAttr = el.getAttribute("tint");
  const tint = tintAttr ? parseFloat(tintAttr) : 0;

  if (rgb) {
    const clean = rgb.length === 8 ? rgb.slice(2) : rgb;
    if (/^[0-9a-fA-F]{6}$/.test(clean)) {
      const hex = `#${clean.toUpperCase()}`;
      return tint ? applyTint(hex, tint) : hex;
    }
  }
  const theme = el.getAttribute("theme");
  if (theme !== null) {
    const idx = parseInt(theme, 10);
    const base = themeColors[idx] ?? DEFAULT_THEME_COLORS[idx] ?? fallback;
    return base ? (tint ? applyTint(base, tint) : base) : fallback;
  }
  const indexed = el.getAttribute("indexed");
  if (indexed !== null) {
    const idx = parseInt(indexed, 10);
    return INDEXED_COLORS[idx] ?? fallback;
  }
  return fallback;
}

function childElements(parent: Element | null | undefined, localName?: string): Element[] {
  if (!parent) return [];
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType !== Node.ELEMENT_NODE) continue;
    const el = n as Element;
    if (!localName || el.localName === localName) out.push(el);
  }
  return out;
}

function firstChild(parent: Element | null | undefined, localName: string): Element | null {
  if (!parent) return null;
  for (let i = 0; i < parent.childNodes.length; i++) {
    const n = parent.childNodes[i];
    if (n.nodeType === Node.ELEMENT_NODE && (n as Element).localName === localName) {
      return n as Element;
    }
  }
  return null;
}

function parseThemeColors(themeDoc: Document | null): string[] {
  const colors = [...DEFAULT_THEME_COLORS];
  if (!themeDoc) return colors;
  const clrScheme = themeDoc.getElementsByTagName("*").length
    ? Array.from(themeDoc.getElementsByTagName("*")).find((e) => e.localName === "clrScheme")
    : undefined;
  if (!clrScheme) return colors;
  // OOXML theme index mapping: 0=lt1, 1=dk1, 2=lt2, 3=dk2, 4..9=accent1..6
  const slotNames = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"];
  slotNames.forEach((slot, idx) => {
    const el = firstChild(clrScheme, slot);
    if (!el) return;
    const srgb = firstChild(el, "srgbClr");
    const sys = firstChild(el, "sysClr");
    const val = srgb?.getAttribute("val") || sys?.getAttribute("lastClr");
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) {
      colors[idx] = `#${val.toUpperCase()}`;
    }
  });
  return colors;
}

function parseStylesXml(stylesDoc: Document | null, themeColors: string[]): ParsedStyles {
  const defaultFont: CellFont = {
    name: "Calibri",
    sizePt: 11,
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    color: "#000000",
  };
  const empty: ParsedStyles = {
    fonts: [defaultFont],
    fills: [null],
    borders: [{}],
    xfs: [{ fontId: 0, fillId: 0, borderId: 0, align: { wrapText: false, indent: 0 } }],
  };
  if (!stylesDoc) return empty;
  const root = stylesDoc.documentElement;

  const fonts: CellFont[] = [];
  for (const f of childElements(firstChild(root, "fonts"), "font")) {
    const nameEl = firstChild(f, "name");
    const szEl = firstChild(f, "sz");
    const bEl = firstChild(f, "b");
    const iEl = firstChild(f, "i");
    const uEl = firstChild(f, "u");
    const sEl = firstChild(f, "strike");
    const cEl = firstChild(f, "color");
    fonts.push({
      name: nameEl?.getAttribute("val") || "Calibri",
      sizePt: parseFloat(szEl?.getAttribute("val") || "11") || 11,
      bold: Boolean(bEl && bEl.getAttribute("val") !== "0" && bEl.getAttribute("val") !== "false"),
      italic: Boolean(iEl && iEl.getAttribute("val") !== "0" && iEl.getAttribute("val") !== "false"),
      underline: Boolean(uEl && uEl.getAttribute("val") !== "none"),
      strike: Boolean(sEl && sEl.getAttribute("val") !== "0" && sEl.getAttribute("val") !== "false"),
      color: resolveColor(cEl, themeColors, "#000000") || "#000000",
    });
  }

  const fills: (string | null)[] = [];
  for (const fl of childElements(firstChild(root, "fills"), "fill")) {
    const pf = firstChild(fl, "patternFill");
    const pType = pf?.getAttribute("patternType") || "none";
    if (pType === "solid") {
      const fg = resolveColor(firstChild(pf, "fgColor"), themeColors, null);
      fills.push(fg);
    } else {
      fills.push(null);
    }
  }

  const borders: CellBorder[] = [];
  for (const b of childElements(firstChild(root, "borders"), "border")) {
    const readSide = (name: string): BorderSide | undefined => {
      const side = firstChild(b, name);
      const st = side?.getAttribute("style");
      if (!st || st === "none") return undefined;
      const col = resolveColor(firstChild(side, "color"), themeColors, "#000000") || "#000000";
      return { style: st, color: col };
    };
    borders.push({
      top: readSide("top"),
      right: readSide("right"),
      bottom: readSide("bottom"),
      left: readSide("left"),
    });
  }

  const xfs: CellXf[] = [];
  for (const xf of childElements(firstChild(root, "cellXfs"), "xf")) {
    const al = firstChild(xf, "alignment");
    xfs.push({
      fontId: parseInt(xf.getAttribute("fontId") || "0", 10) || 0,
      fillId: parseInt(xf.getAttribute("fillId") || "0", 10) || 0,
      borderId: parseInt(xf.getAttribute("borderId") || "0", 10) || 0,
      align: {
        horizontal: al?.getAttribute("horizontal") || undefined,
        vertical: al?.getAttribute("vertical") || undefined,
        wrapText: al?.getAttribute("wrapText") === "1" || al?.getAttribute("wrapText") === "true",
        indent: parseInt(al?.getAttribute("indent") || "0", 10) || 0,
      },
    });
  }

  return {
    fonts: fonts.length ? fonts : empty.fonts,
    fills: fills.length ? fills : empty.fills,
    borders: borders.length ? borders : empty.borders,
    xfs: xfs.length ? xfs : empty.xfs,
  };
}

function parseSharedStrings(ssDoc: Document | null, themeColors: string[]): (RichRun[] | null)[] {
  if (!ssDoc) return [];
  const out: (RichRun[] | null)[] = [];
  for (const si of childElements(ssDoc.documentElement, "si")) {
    const rEls = childElements(si, "r");
    if (rEls.length <= 1) {
      out.push(null); // Plain string; SheetJS cell.w already gives exact display text.
      continue;
    }
    const runs: RichRun[] = [];
    for (const r of rEls) {
      const tEl = firstChild(r, "t");
      const text = tEl?.textContent ?? "";
      const rPr = firstChild(r, "rPr");
      const font: Partial<CellFont> = {};
      if (rPr) {
        const b = firstChild(rPr, "b");
        const i = firstChild(rPr, "i");
        const u = firstChild(rPr, "u");
        const sz = firstChild(rPr, "sz");
        const rFont = firstChild(rPr, "rFont");
        const col = firstChild(rPr, "color");
        if (b && b.getAttribute("val") !== "0") font.bold = true;
        if (i && i.getAttribute("val") !== "0") font.italic = true;
        if (u && u.getAttribute("val") !== "none") font.underline = true;
        if (sz?.getAttribute("val")) font.sizePt = parseFloat(sz.getAttribute("val")!);
        if (rFont?.getAttribute("val")) font.name = rFont.getAttribute("val")!;
        const resolved = resolveColor(col, themeColors, null);
        if (resolved) font.color = resolved;
      }
      runs.push({ text, font });
    }
    out.push(runs);
  }
  return out;
}

function parseRelsMap(relsDoc: Document | null, baseDir: string): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsDoc) return map;
  const rels = relsDoc.getElementsByTagName("Relationship");
  for (let i = 0; i < rels.length; i++) {
    const id = rels[i].getAttribute("Id");
    const target = rels[i].getAttribute("Target");
    if (!id || !target) continue;
    let resolved = target;
    if (target.startsWith("/")) {
      resolved = target.slice(1);
    } else {
      const parts = (baseDir ? `${baseDir}/${target}` : target).split("/");
      const stack: string[] = [];
      for (const seg of parts) {
        if (!seg || seg === ".") continue;
        if (seg === "..") stack.pop();
        else stack.push(seg);
      }
      resolved = stack.join("/");
    }
    map.set(id, resolved);
  }
  return map;
}

function parseChartXml(chartDoc: Document, themeColors: string[]): ParsedChart | null {
  const all = Array.from(chartDoc.getElementsByTagName("*"));
  const findFirst = (name: string) => all.find((e) => e.localName === name) ?? null;

  const barChart = findFirst("barChart");
  const lineChart = findFirst("lineChart");
  const pieChart = findFirst("pieChart");
  const chartNode = barChart || lineChart || pieChart;
  if (!chartNode) return null;

  const kind: "bar" | "line" | "pie" = barChart ? "bar" : lineChart ? "line" : "pie";
  const barDirEl = firstChild(chartNode, "barDir");
  const barDir: "col" | "bar" = barDirEl?.getAttribute("val") === "bar" ? "bar" : "col";
  const groupingEl = firstChild(chartNode, "grouping");
  const grouping: "clustered" | "stacked" =
    groupingEl?.getAttribute("val") === "stacked" ? "stacked" : "clustered";

  const chartEl = findFirst("chart");
  const titleEl = firstChild(chartEl, "title");
  const titleText = titleEl
    ? Array.from(titleEl.getElementsByTagName("*"))
        .filter((e) => e.localName === "t")
        .map((e) => e.textContent || "")
        .join("")
        .trim()
    : "";

  const valAx = findFirst("valAx");
  const yTitleEl = firstChild(valAx, "title");
  const yAxisTitle = yTitleEl
    ? Array.from(yTitleEl.getElementsByTagName("*"))
        .filter((e) => e.localName === "t")
        .map((e) => e.textContent || "")
        .join("")
        .trim()
    : "";
  const scaling = firstChild(valAx, "scaling");
  const yMinStr = firstChild(scaling, "min")?.getAttribute("val");
  const yMaxStr = firstChild(scaling, "max")?.getAttribute("val");
  const yMajorStr = firstChild(valAx, "majorUnit")?.getAttribute("val");

  const defaultPalette = [
    themeColors[4] || "#4472C4",
    themeColors[5] || "#ED7D31",
    themeColors[6] || "#A5A5A5",
    themeColors[7] || "#FFC000",
    themeColors[8] || "#5B9BD5",
    themeColors[9] || "#70AD47",
  ];

  const series: ChartSeries[] = [];
  const serEls = childElements(chartNode, "ser");
  serEls.forEach((ser, idx) => {
    const tx = firstChild(ser, "tx");
    let name = `Series ${idx + 1}`;
    if (tx) {
      const v = Array.from(tx.getElementsByTagName("*")).find((e) => e.localName === "v");
      if (v?.textContent) name = v.textContent.trim();
    }

    const spPr = firstChild(ser, "spPr");
    const solidFill = firstChild(spPr, "solidFill");
    const srgb = firstChild(solidFill, "srgbClr")?.getAttribute("val");
    const fillColor = srgb ? `#${srgb.toUpperCase()}` : defaultPalette[idx % defaultPalette.length];
    const ln = firstChild(spPr, "ln");
    const lnSrgb = firstChild(firstChild(ln, "solidFill"), "srgbClr")?.getAttribute("val");
    const strokeColor = lnSrgb ? `#${lnSrgb.toUpperCase()}` : fillColor;

    const categories: string[] = [];
    const catEl = firstChild(ser, "cat");
    if (catEl) {
      const pts = Array.from(catEl.getElementsByTagName("*")).filter((e) => e.localName === "pt");
      pts.sort((a, b) => parseInt(a.getAttribute("idx") || "0", 10) - parseInt(b.getAttribute("idx") || "0", 10));
      for (const pt of pts) {
        const v = firstChild(pt, "v");
        categories.push(v?.textContent || "");
      }
    }

    const values: number[] = [];
    const valEl = firstChild(ser, "val");
    if (valEl) {
      const pts = Array.from(valEl.getElementsByTagName("*")).filter((e) => e.localName === "pt");
      pts.sort((a, b) => parseInt(a.getAttribute("idx") || "0", 10) - parseInt(b.getAttribute("idx") || "0", 10));
      for (const pt of pts) {
        const v = firstChild(pt, "v");
        const num = parseFloat(v?.textContent || "0");
        values.push(Number.isFinite(num) ? num : 0);
      }
    }

    series.push({ name, categories, values, fillColor, strokeColor });
  });

  if (series.length === 0) return null;

  return {
    kind,
    barDir,
    grouping,
    title: titleText,
    yAxisTitle,
    yMin: yMinStr !== undefined && yMinStr !== null ? parseFloat(yMinStr) : undefined,
    yMax: yMaxStr !== undefined && yMaxStr !== null ? parseFloat(yMaxStr) : undefined,
    yMajorUnit: yMajorStr !== undefined && yMajorStr !== null ? parseFloat(yMajorStr) : undefined,
    showLegend: Boolean(firstChild(chartEl, "legend")),
    series,
  };
}

function escapeXml(str: string): string {
  return str
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function wrapChartLabel(text: string, maxChars: number): string[] {
  const words = text.trim().split(/\s+/);
  const lines: string[] = [];
  let cur = "";
  for (const w of words) {
    if (!cur) cur = w;
    else if (cur.length + 1 + w.length <= maxChars) cur += ` ${w}`;
    else {
      lines.push(cur);
      cur = w;
    }
  }
  if (cur) lines.push(cur);
  return lines.slice(0, 3);
}

function renderChartSvg(chart: ParsedChart, widthPx: number, heightPx: number): string {
  const W = Math.max(180, Math.round(widthPx));
  const H = Math.max(120, Math.round(heightPx));
  const categories = chart.series[0]?.categories || [];
  const catCount = Math.max(categories.length, chart.series[0]?.values.length || 0);
  if (catCount === 0) return "";

  const allVals = chart.series.flatMap((s) => s.values);
  const rawMax = Math.max(1, ...allVals);
  const yMin = chart.yMin ?? 0;
  const yMax = chart.yMax ?? Math.ceil(rawMax * 1.15);
  const yStep = chart.yMajorUnit && chart.yMajorUnit > 0 ? chart.yMajorUnit : Math.max(1, Math.ceil((yMax - yMin) / 5));

  const titleH = chart.title ? Math.max(22, Math.round(H * 0.11)) : 8;
  const legendH = chart.showLegend ? Math.max(20, Math.round(H * 0.1)) : 6;
  const padLeft = chart.yAxisTitle ? 48 : 34;
  const padRight = 14;
  const padTop = titleH + 8;
  const padBottom = legendH + 34;

  const plotW = Math.max(60, W - padLeft - padRight);
  const plotH = Math.max(40, H - padTop - padBottom);
  const fontSize = Math.max(8, Math.min(11, Math.round(W * 0.024)));
  const titleFs = Math.max(10, Math.min(14, Math.round(W * 0.032)));

  const parts: string[] = [];
  parts.push(
    `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" style="display:block;background:#ffffff;border:1px solid #D9D9D9;font-family:Calibri,Arial,sans-serif;">`,
  );

  // Title
  if (chart.title) {
    parts.push(
      `<text x="${(W / 2).toFixed(1)}" y="${Math.round(titleH * 0.78)}" text-anchor="middle" font-size="${titleFs}" font-weight="600" fill="#333333">${escapeXml(chart.title)}</text>`,
    );
  }

  // Gridlines & Y-axis ticks
  const yRange = Math.max(0.001, yMax - yMin);
  for (let v = yMin; v <= yMax + 0.0001; v += yStep) {
    const py = padTop + plotH - ((v - yMin) / yRange) * plotH;
    parts.push(
      `<line x1="${padLeft}" y1="${py.toFixed(1)}" x2="${padLeft + plotW}" y2="${py.toFixed(1)}" stroke="${v === yMin ? "#BFBFBF" : "#E6E6E6"}" stroke-width="1"/>`,
    );
    const lbl = Number.isInteger(v) ? String(v) : v.toFixed(1);
    parts.push(
      `<text x="${padLeft - 6}" y="${(py + fontSize * 0.35).toFixed(1)}" text-anchor="end" font-size="${fontSize}" fill="#595959">${escapeXml(lbl)}</text>`,
    );
  }

  // Y-axis title
  if (chart.yAxisTitle) {
    const ty = padTop + plotH / 2;
    parts.push(
      `<text x="14" y="${ty.toFixed(1)}" text-anchor="middle" font-size="${fontSize}" fill="#595959" transform="rotate(-90 14 ${ty.toFixed(1)})">${escapeXml(chart.yAxisTitle)}</text>`,
    );
  }

  // Bars or lines
  const groupW = plotW / catCount;
  const nSer = chart.series.length;

  if (chart.kind === "line") {
    for (const s of chart.series) {
      const pts = s.values.map((v, idx) => {
        const cx = padLeft + idx * groupW + groupW / 2;
        const cy = padTop + plotH - ((v - yMin) / yRange) * plotH;
        return `${cx.toFixed(1)},${cy.toFixed(1)}`;
      });
      parts.push(
        `<polyline fill="none" stroke="${s.fillColor}" stroke-width="2" points="${pts.join(" ")}"/>`,
      );
      s.values.forEach((v, idx) => {
        const cx = padLeft + idx * groupW + groupW / 2;
        const cy = padTop + plotH - ((v - yMin) / yRange) * plotH;
        parts.push(`<circle cx="${cx.toFixed(1)}" cy="${cy.toFixed(1)}" r="3" fill="${s.fillColor}"/>`);
      });
    }
  } else {
    const innerPad = groupW * 0.2;
    const barGap = 3;
    const barW = Math.max(4, (groupW - innerPad * 2 - barGap * (nSer - 1)) / nSer);
    for (let c = 0; c < catCount; c++) {
      const gx = padLeft + c * groupW + innerPad;
      chart.series.forEach((s, sIdx) => {
        const val = s.values[c] ?? 0;
        const bh = Math.max(0, ((val - yMin) / yRange) * plotH);
        const bx = gx + sIdx * (barW + barGap);
        const by = padTop + plotH - bh;
        if (bh > 0.5) {
          parts.push(
            `<rect x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW.toFixed(1)}" height="${bh.toFixed(1)}" fill="${s.fillColor}" stroke="${s.strokeColor}" stroke-width="0.75"/>`,
          );
        }
      });
    }
  }

  // Category X-axis labels
  const maxLabelChars = Math.max(8, Math.floor(groupW / (fontSize * 0.52)));
  for (let c = 0; c < catCount; c++) {
    const cx = padLeft + c * groupW + groupW / 2;
    const lines = wrapChartLabel(categories[c] || String(c + 1), maxLabelChars);
    lines.forEach((line, lIdx) => {
      const ly = padTop + plotH + fontSize + 4 + lIdx * (fontSize + 1.5);
      parts.push(
        `<text x="${cx.toFixed(1)}" y="${ly.toFixed(1)}" text-anchor="middle" font-size="${Math.max(7.5, fontSize - 0.5)}" fill="#595959">${escapeXml(line)}</text>`,
      );
    });
  }

  // Legend
  if (chart.showLegend) {
    const legY = H - Math.round(legendH * 0.42);
    const itemWidths = chart.series.map((s) => 16 + s.name.length * (fontSize * 0.58) + 12);
    const totalLegW = itemWidths.reduce((a, b) => a + b, 0);
    let lx = Math.max(12, (W - totalLegW) / 2);
    chart.series.forEach((s, idx) => {
      parts.push(
        `<rect x="${lx.toFixed(1)}" y="${(legY - fontSize * 0.72).toFixed(1)}" width="9" height="9" fill="${s.fillColor}" stroke="${s.strokeColor}" stroke-width="0.6"/>`,
      );
      parts.push(
        `<text x="${(lx + 13).toFixed(1)}" y="${legY.toFixed(1)}" font-size="${fontSize}" fill="#444444">${escapeXml(s.name)}</text>`,
      );
      lx += itemWidths[idx];
    });
  }

  parts.push("</svg>");
  return parts.join("");
}

function borderSideToCss(side: BorderSide | undefined, scale: number): string {
  if (!side) return "none";
  const st = side.style;
  let wPt = 0.75;
  let cssStyle = "solid";
  if (st === "hair") wPt = 0.5;
  else if (st === "thin") wPt = 0.75;
  else if (st === "medium" || st === "mediumDashed" || st === "mediumDashDot") wPt = 1.5;
  else if (st === "thick") wPt = 2.25;
  else if (st === "double") {
    wPt = 2.25;
    cssStyle = "double";
  }
  if (/dashed/i.test(st)) cssStyle = "dashed";
  else if (/dotted/i.test(st)) cssStyle = "dotted";

  const scaledW = Math.max(0.6, wPt * scale);
  return `${scaledW.toFixed(2)}pt ${cssStyle} ${side.color}`;
}

function fontStack(name: string): string {
  const n = name.trim();
  const low = n.toLowerCase();
  if (low === "calibri") return "Calibri, Carlito, Arial, Helvetica, sans-serif";
  if (low === "aptos") return "Aptos, Calibri, Carlito, Arial, Helvetica, sans-serif";
  if (low === "arial") return "Arial, Helvetica, sans-serif";
  if (low === "segoe ui") return "'Segoe UI', Tahoma, Geneva, sans-serif";
  if (low === "times new roman") return "'Times New Roman', Times, serif";
  if (low === "cambria") return "Cambria, Georgia, serif";
  if (low === "consolas") return "Consolas, 'Courier New', monospace";
  const q = /\s/.test(n) ? `'${n}'` : n;
  return `${q}, Calibri, Arial, sans-serif`;
}

function excelColWidthToPt(chars: number): number {
  // Excel column width -> pixels = floor((chars * 7 + 5)), converted to pt (0.75 pt/px).
  return Math.max(14, (chars * 7 + 5) * 0.75);
}

async function parseXlsxWorkbook(
  arrayBuffer: ArrayBuffer,
  wb: XLSXTypes.WorkBook,
): Promise<ParsedSheet[]> {
  const JSZip = (await import("jszip")).default;
  const zip = await JSZip.loadAsync(arrayBuffer);
  const parser = new DOMParser();

  const readXml = async (path: string): Promise<Document | null> => {
    const f = zip.file(path);
    if (!f) return null;
    return parser.parseFromString(await f.async("string"), "text/xml");
  };

  const wbDoc = await readXml("xl/workbook.xml");
  const wbRelsDoc = await readXml("xl/_rels/workbook.xml.rels");
  if (!wbDoc || !wbRelsDoc) return [];

  const themeDoc = await readXml("xl/theme/theme1.xml");
  const themeColors = parseThemeColors(themeDoc);
  const stylesDoc = await readXml("xl/styles.xml");
  const styles = parseStylesXml(stylesDoc, themeColors);
  const ssDoc = await readXml("xl/sharedStrings.xml");
  const sharedRichRuns = parseSharedStrings(ssDoc, themeColors);

  const wbRels = parseRelsMap(wbRelsDoc, "xl");

  // Parse definedNames for _xlnm.Print_Area and _xlnm.Print_Titles per localSheetId
  const printAreas = new Map<number, MergeRange>();
  const printTitles = new Map<number, [number, number]>();
  const definedNames = wbDoc.getElementsByTagName("definedName");
  for (let i = 0; i < definedNames.length; i++) {
    const dn = definedNames[i];
    const name = dn.getAttribute("name") || "";
    const localIdStr = dn.getAttribute("localSheetId");
    if (localIdStr === null) continue;
    const localId = parseInt(localIdStr, 10);
    const val = (dn.textContent || "").trim();
    const bang = val.lastIndexOf("!");
    const refPart = (bang >= 0 ? val.slice(bang + 1) : val).split(",")[0].trim();

    if (name === "_xlnm.Print_Area") {
      const range = parseRangeRef(refPart);
      if (range) printAreas.set(localId, range);
    } else if (name === "_xlnm.Print_Titles") {
      const rowMatch = refPart.match(/\$?(\d+):\$?(\d+)/);
      if (rowMatch) {
        printTitles.set(localId, [parseInt(rowMatch[1], 10) - 1, parseInt(rowMatch[2], 10) - 1]);
      }
    }
  }

  const sheetEls = Array.from(wbDoc.getElementsByTagName("sheet"));
  const parsedSheets: ParsedSheet[] = [];

  for (let sIdx = 0; sIdx < sheetEls.length; sIdx++) {
    const sEl = sheetEls[sIdx];
    const sheetName = sEl.getAttribute("name") || wb.SheetNames[sIdx] || `Sheet ${sIdx + 1}`;
    const state = sEl.getAttribute("state");
    if (state === "hidden" || state === "veryHidden") continue;

    const rId = sEl.getAttribute("r:id") || sEl.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    const sheetPath = rId ? wbRels.get(rId) : undefined;
    if (!sheetPath) continue;
    const sheetDoc = await readXml(sheetPath);
    if (!sheetDoc) continue;

    const root = sheetDoc.documentElement;
    const ws = wb.Sheets[sheetName];

    // Page setup & margins
    const sheetPr = firstChild(root, "sheetPr");
    const pageSetUpPr = firstChild(sheetPr, "pageSetUpPr");
    const fitToPage = pageSetUpPr?.getAttribute("fitToPage") === "1" || pageSetUpPr?.getAttribute("fitToPage") === "true";

    const pageSetup = firstChild(root, "pageSetup");
    const paperSizeCode = parseInt(pageSetup?.getAttribute("paperSize") || "9", 10) || 9;
    const orientation = pageSetup?.getAttribute("orientation") || "portrait";
    const [baseW, baseH] = PAPER_SIZES_PT[paperSizeCode] || PAPER_SIZES_PT[9];
    const pageWidthPt = orientation === "landscape" ? Math.max(baseW, baseH) : Math.min(baseW, baseH);
    const pageHeightPt = orientation === "landscape" ? Math.min(baseW, baseH) : Math.max(baseW, baseH);

    // OOXML spec: when fitToPage="1", omitted fitToWidth/fitToHeight default to 1.
    const ftwAttr = pageSetup?.getAttribute("fitToWidth");
    const fthAttr = pageSetup?.getAttribute("fitToHeight");
    const fitToWidth = ftwAttr !== null && ftwAttr !== undefined ? parseInt(ftwAttr, 10) : 1;
    const fitToHeight = fthAttr !== null && fthAttr !== undefined ? parseInt(fthAttr, 10) : 1;
    const pageScalePct = parseInt(pageSetup?.getAttribute("scale") || "100", 10) || 100;

    const pm = firstChild(root, "pageMargins");
    const inToPt = (attrVal: string | null, fallbackIn: number) =>
      Math.max(12, (parseFloat(attrVal || "") || fallbackIn) * 72);
    const marginLeftPt = inToPt(pm?.getAttribute("left") ?? null, 0.35);
    const marginRightPt = inToPt(pm?.getAttribute("right") ?? null, 0.35);
    const marginTopPt = inToPt(pm?.getAttribute("top") ?? null, 0.4);
    const marginBottomPt = inToPt(pm?.getAttribute("bottom") ?? null, 0.4);

    const printOpts = firstChild(root, "printOptions");
    const showGridLines = printOpts?.getAttribute("gridLines") === "1";

    // Frozen rows (useful fallback for continuation headers on long multi-page tables)
    let frozenRows = 0;
    const sheetView = firstChild(firstChild(root, "sheetViews"), "sheetView");
    const pane = firstChild(sheetView, "pane");
    if (pane?.getAttribute("state") === "frozen" && pane.getAttribute("ySplit")) {
      frozenRows = parseInt(pane.getAttribute("ySplit")!, 10) || 0;
    }

    // Default row height & column widths
    const sfPr = firstChild(root, "sheetFormatPr");
    const defaultRowHeightPt = parseFloat(sfPr?.getAttribute("defaultRowHeight") || "15") || 15;
    const defaultColWidthChars = parseFloat(sfPr?.getAttribute("defaultColWidth") || "10") || 10;

    const colWidthsPt: number[] = [];
    for (const colEl of childElements(firstChild(root, "cols"), "col")) {
      const minC = Math.max(1, parseInt(colEl.getAttribute("min") || "1", 10)) - 1;
      const maxC = Math.min(200, parseInt(colEl.getAttribute("max") || String(minC + 1), 10)) - 1;
      const hidden = colEl.getAttribute("hidden") === "1";
      const wChars = parseFloat(colEl.getAttribute("width") || String(defaultColWidthChars)) || defaultColWidthChars;
      const wPt = hidden ? 0 : excelColWidthToPt(wChars);
      for (let c = minC; c <= maxC; c++) {
        colWidthsPt[c] = wPt;
      }
    }

    // Merges
    const merges: MergeRange[] = [];
    for (const mc of childElements(firstChild(root, "mergeCells"), "mergeCell")) {
      const ref = mc.getAttribute("ref");
      if (!ref) continue;
      const parsed = parseRangeRef(ref);
      if (parsed) merges.push(parsed);
    }

    // Rows & cells
    const rowHeightsPt = new Map<number, number>();
    const cellStyleIdx = new Map<string, number>();
    const cellValues = new Map<string, string>();
    const cellRichRuns = new Map<string, RichRun[]>();
    const cellIsNumeric = new Set<string>();

    let minR = Infinity;
    let minC = Infinity;
    let maxR = -1;
    let maxC = -1;

    const sheetData = firstChild(root, "sheetData");
    for (const rowEl of childElements(sheetData, "row")) {
      const r = (parseInt(rowEl.getAttribute("r") || "0", 10) || 1) - 1;
      const hiddenRow = rowEl.getAttribute("hidden") === "1";
      if (hiddenRow) {
        rowHeightsPt.set(r, 0);
        continue;
      }
      const htAttr = rowEl.getAttribute("ht");
      if (htAttr) {
        const ht = parseFloat(htAttr);
        if (Number.isFinite(ht) && ht > 0) rowHeightsPt.set(r, ht);
      }

      for (const cEl of childElements(rowEl, "c")) {
        const ref = cEl.getAttribute("r");
        if (!ref) continue;
        const pos = parseCellRef(ref);
        if (!pos) continue;
        const key = `${pos.r},${pos.c}`;
        const sAttr = cEl.getAttribute("s");
        const sIdxVal = sAttr ? parseInt(sAttr, 10) || 0 : 0;
        cellStyleIdx.set(key, sIdxVal);

        const tAttr = cEl.getAttribute("t") || "";
        const vEl = firstChild(cEl, "v");
        const wsCell = ws ? (ws[ref] as XLSXTypes.CellObject | undefined) : undefined;

        let displayVal = "";
        if (wsCell) {
          if (wsCell.w !== undefined && wsCell.w !== null) {
            displayVal = String(wsCell.w);
          } else if (wsCell.v !== undefined && wsCell.v !== null) {
            displayVal = String(wsCell.v);
          }
          if (wsCell.t === "n") cellIsNumeric.add(key);
        } else if (vEl?.textContent) {
          displayVal = vEl.textContent;
        }

        // Preserve rich-text multi-run formatting from sharedStrings when present
        if (tAttr === "s" && vEl?.textContent) {
          const ssIdx = parseInt(vEl.textContent, 10);
          const rich = sharedRichRuns[ssIdx];
          if (rich && rich.length > 1) {
            cellRichRuns.set(key, rich);
          }
        }

        if (displayVal !== "") {
          cellValues.set(key, displayVal);
        }

        // Determine non-empty visual bounds (any cell with value, non-null fill, or border)
        const xf = styles.xfs[sIdxVal];
        const hasVisual =
          displayVal.trim() !== "" ||
          Boolean(xf && styles.fills[xf.fillId]) ||
          Boolean(
            xf &&
              styles.borders[xf.borderId] &&
              (styles.borders[xf.borderId].top ||
                styles.borders[xf.borderId].bottom ||
                styles.borders[xf.borderId].left ||
                styles.borders[xf.borderId].right),
          );
        if (hasVisual) {
          minR = Math.min(minR, pos.r);
          minC = Math.min(minC, pos.c);
          maxR = Math.max(maxR, pos.r);
          maxC = Math.max(maxC, pos.c);
        }
      }
    }

    // Parse embedded drawings (charts & images)
    const overlays: SheetOverlay[] = [];
    const drawingEl = firstChild(root, "drawing");
    const drawingRelId =
      drawingEl?.getAttribute("r:id") ||
      drawingEl?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
    if (drawingRelId) {
      const sheetDir = sheetPath.includes("/") ? sheetPath.slice(0, sheetPath.lastIndexOf("/")) : "";
      const sheetFile = sheetPath.includes("/") ? sheetPath.slice(sheetPath.lastIndexOf("/") + 1) : sheetPath;
      const sheetRelsDoc = await readXml(`${sheetDir}/_rels/${sheetFile}.rels`);
      const sheetRels = parseRelsMap(sheetRelsDoc, sheetDir);
      const drawingPath = sheetRels.get(drawingRelId);
      if (drawingPath) {
        const drawingDoc = await readXml(drawingPath);
        const drawDir = drawingPath.includes("/") ? drawingPath.slice(0, drawingPath.lastIndexOf("/")) : "";
        const drawFile = drawingPath.includes("/") ? drawingPath.slice(drawingPath.lastIndexOf("/") + 1) : drawingPath;
        const drawRelsDoc = await readXml(`${drawDir}/_rels/${drawFile}.rels`);
        const drawRels = parseRelsMap(drawRelsDoc, drawDir);

        if (drawingDoc) {
          const emuToPt = (s: string | null | undefined) => (parseFloat(s || "0") || 0) / 12700;
          const anchors = [
            ...childElements(drawingDoc.documentElement, "oneCellAnchor"),
            ...childElements(drawingDoc.documentElement, "twoCellAnchor"),
          ];
          for (const anchor of anchors) {
            const fromEl = firstChild(anchor, "from");
            if (!fromEl) continue;
            const fromCol = parseInt(firstChild(fromEl, "col")?.textContent || "0", 10) || 0;
            const fromRow = parseInt(firstChild(fromEl, "row")?.textContent || "0", 10) || 0;
            const fromColOffPt = emuToPt(firstChild(fromEl, "colOff")?.textContent);
            const fromRowOffPt = emuToPt(firstChild(fromEl, "rowOff")?.textContent);

            const toEl = firstChild(anchor, "to");
            const extEl = firstChild(anchor, "ext");

            const overlay: SheetOverlay = {
              fromCol,
              fromColOffPt,
              fromRow,
              fromRowOffPt,
            };
            if (toEl) {
              overlay.toCol = parseInt(firstChild(toEl, "col")?.textContent || "0", 10) || 0;
              overlay.toRow = parseInt(firstChild(toEl, "row")?.textContent || "0", 10) || 0;
              overlay.toColOffPt = emuToPt(firstChild(toEl, "colOff")?.textContent);
              overlay.toRowOffPt = emuToPt(firstChild(toEl, "rowOff")?.textContent);
            } else if (extEl) {
              overlay.widthPt = emuToPt(extEl.getAttribute("cx"));
              overlay.heightPt = emuToPt(extEl.getAttribute("cy"));
            }

            // Chart reference?
            const chartRefEl = Array.from(anchor.getElementsByTagName("*")).find((e) => e.localName === "chart");
            const cRelId =
              chartRefEl?.getAttribute("r:id") ||
              chartRefEl?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "id");
            if (cRelId) {
              const chartPath = drawRels.get(cRelId);
              const chartDoc = chartPath ? await readXml(chartPath) : null;
              if (chartDoc) {
                const parsedChart = parseChartXml(chartDoc, themeColors);
                if (parsedChart) {
                  overlay.chart = parsedChart;
                  overlays.push(overlay);
                }
              }
            }

            // Image reference?
            const blipEl = Array.from(anchor.getElementsByTagName("*")).find((e) => e.localName === "blip");
            const imgRelId =
              blipEl?.getAttribute("r:embed") ||
              blipEl?.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "embed");
            if (imgRelId) {
              const imgPath = drawRels.get(imgRelId);
              const imgFile = imgPath ? zip.file(imgPath) : null;
              if (imgFile && imgPath) {
                const b64 = await imgFile.async("base64");
                const ext = imgPath.split(".").pop()?.toLowerCase() || "png";
                const mime = ext === "jpg" || ext === "jpeg" ? "image/jpeg" : ext === "gif" ? "image/gif" : "image/png";
                overlay.imageDataUrl = `data:${mime};base64,${b64}`;
                overlays.push(overlay);
              }
            }
          }
        }
      }
    }

    if (maxR < 0 || maxC < 0) continue;

    // Respect _xlnm.Print_Area when present, else use detected visual bounds.
    const pa = printAreas.get(sIdx);
    const r1 = pa ? Math.max(0, pa.r1) : minR;
    const c1 = pa ? Math.max(0, pa.c1) : minC;
    const r2 = pa ? Math.max(pa.r2, maxR) : maxR;
    const c2 = pa ? Math.max(pa.c2, maxC) : maxC;

    // Ensure every col in [c1..c2] has a sensible width
    for (let c = c1; c <= c2; c++) {
      if (colWidthsPt[c] === undefined) {
        colWidthsPt[c] = excelColWidthToPt(defaultColWidthChars);
      }
    }

    parsedSheets.push({
      name: sheetName,
      r1,
      c1,
      r2,
      c2,
      colWidthsPt,
      rowHeightsPt,
      defaultRowHeightPt,
      merges,
      cellStyleIdx,
      cellValues,
      cellRichRuns,
      cellIsNumeric,
      styles,
      pageWidthPt,
      pageHeightPt,
      marginLeftPt,
      marginRightPt,
      marginTopPt,
      marginBottomPt,
      fitToPage,
      fitToWidth,
      fitToHeight,
      pageScalePct,
      showGridLines,
      printTitleRows: printTitles.get(sIdx),
      frozenRows,
      overlays,
    });
  }

  return parsedSheets;
}

/** Fallback parser for legacy .xls and .csv files (non-OOXML). */
function parseLegacyWorkbook(wb: XLSXTypes.WorkBook, XLSX: typeof XLSXTypes): ParsedSheet[] {
  const sheets: ParsedSheet[] = [];
  const defaultStyles: ParsedStyles = {
    fonts: [
      { name: "Calibri", sizePt: 10, bold: false, italic: false, underline: false, strike: false, color: "#1F1F1F" },
      { name: "Calibri", sizePt: 10, bold: true, italic: false, underline: false, strike: false, color: "#FFFFFF" },
    ],
    fills: [null, "#262626", "#F7F7F5"],
    borders: [
      {
        top: { style: "thin", color: "#D4D4D4" },
        right: { style: "thin", color: "#D4D4D4" },
        bottom: { style: "thin", color: "#D4D4D4" },
        left: { style: "thin", color: "#D4D4D4" },
      },
    ],
    xfs: [
      { fontId: 0, fillId: 0, borderId: 0, align: { vertical: "center", wrapText: true, indent: 0 } },
      { fontId: 1, fillId: 1, borderId: 0, align: { horizontal: "left", vertical: "center", wrapText: true, indent: 0 } },
      { fontId: 0, fillId: 2, borderId: 0, align: { vertical: "center", wrapText: true, indent: 0 } },
    ],
  };

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws || !ws["!ref"]) continue;
    const range = XLSX.utils.decode_range(ws["!ref"]);
    const cellValues = new Map<string, string>();
    const cellStyleIdx = new Map<string, number>();
    const cellIsNumeric = new Set<string>();
    const colMaxLen: number[] = [];

    let hasAny = false;
    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const ref = `${indexToColLetters(c)}${r + 1}`;
        const cell = ws[ref] as XLSXTypes.CellObject | undefined;
        const val = cell?.w !== undefined ? String(cell.w) : cell?.v !== undefined ? String(cell.v) : "";
        const key = `${r},${c}`;
        if (val.trim()) {
          hasAny = true;
          cellValues.set(key, val);
          if (cell?.t === "n") cellIsNumeric.add(key);
          colMaxLen[c] = Math.max(colMaxLen[c] || 8, Math.min(val.length + 3, 42));
        }
        cellStyleIdx.set(key, r === range.s.r ? 1 : (r - range.s.r) % 2 === 0 ? 2 : 0);
      }
    }
    if (!hasAny) continue;

    const numCols = range.e.c - range.s.c + 1;
    const isLandscape = numCols > 5;
    const colWidthsPt: number[] = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      colWidthsPt[c] = excelColWidthToPt(colMaxLen[c] || 12);
    }
    const merges: MergeRange[] = (ws["!merges"] || []).map((m) => ({
      r1: m.s.r,
      c1: m.s.c,
      r2: m.e.r,
      c2: m.e.c,
    }));

    sheets.push({
      name,
      r1: range.s.r,
      c1: range.s.c,
      r2: range.e.r,
      c2: range.e.c,
      colWidthsPt,
      rowHeightsPt: new Map(),
      defaultRowHeightPt: 19,
      merges,
      cellStyleIdx,
      cellValues,
      cellRichRuns: new Map(),
      cellIsNumeric,
      styles: defaultStyles,
      pageWidthPt: isLandscape ? 841.89 : 595.28,
      pageHeightPt: isLandscape ? 595.28 : 841.89,
      marginLeftPt: 24,
      marginRightPt: 24,
      marginTopPt: 28,
      marginBottomPt: 28,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      pageScalePct: 100,
      showGridLines: false,
      frozenRows: 1,
      overlays: [],
    });
  }
  return sheets;
}

function buildSheetTableDom(
  sheet: ParsedSheet,
  rowList: number[],
  scale: number,
  mergeByOrigin: Map<string, MergeRange>,
  coveredByMerge: Set<string>,
): { table: HTMLTableElement; colLeftPt: Map<number, number>; rowTopPt: Map<number, number>; totalWidthPt: number } {
  const table = document.createElement("table");
  table.className = "xlsx-sheet-table";
  table.style.borderCollapse = "collapse";
  table.style.tableLayout = "fixed";

  const colgroup = document.createElement("colgroup");
  const colLeftPt = new Map<number, number>();
  let totalWidthPt = 0;
  for (let c = sheet.c1; c <= sheet.c2; c++) {
    colLeftPt.set(c, totalWidthPt);
    const wPt = (sheet.colWidthsPt[c] ?? 56) * scale;
    totalWidthPt += wPt;
    const col = document.createElement("col");
    col.style.width = `${wPt.toFixed(2)}pt`;
    colgroup.appendChild(col);
  }
  table.style.width = `${totalWidthPt.toFixed(2)}pt`;
  table.appendChild(colgroup);

  const tbody = document.createElement("tbody");
  const rowSet = new Set(rowList);
  const rowTopPt = new Map<number, number>();
  let accY = 0;

  for (const r of rowList) {
    const rawHt = sheet.rowHeightsPt.get(r) ?? sheet.defaultRowHeightPt;
    if (rawHt <= 0) continue;
    rowTopPt.set(r, accY);
    const hPt = rawHt * scale;
    accY += hPt;

    const tr = document.createElement("tr");
    tr.style.height = `${hPt.toFixed(2)}pt`;

    for (let c = sheet.c1; c <= sheet.c2; c++) {
      if ((sheet.colWidthsPt[c] ?? 1) <= 0) continue;
      const key = `${r},${c}`;
      if (coveredByMerge.has(key)) continue;

      const td = document.createElement("td");
      td.style.boxSizing = "border-box";
      td.style.padding = `${(1.8 * scale).toFixed(2)}pt ${(3.8 * scale).toFixed(2)}pt`;
      td.style.overflow = "hidden";

      const merge = mergeByOrigin.get(key);
      let endR = r;
      let endC = c;
      if (merge) {
        endC = Math.min(merge.c2, sheet.c2);
        // Clamp rowspan to rows included on this page slice
        let spanR = 1;
        for (let rr = r + 1; rr <= merge.r2; rr++) {
          if (rowSet.has(rr)) {
            spanR++;
            endR = rr;
          }
        }
        const spanC = endC - c + 1;
        if (spanC > 1) td.colSpan = spanC;
        if (spanR > 1) td.rowSpan = spanR;
      }

      const xfIdx = sheet.cellStyleIdx.get(key) ?? 0;
      const xf = sheet.styles.xfs[xfIdx] ?? sheet.styles.xfs[0];
      const font = sheet.styles.fonts[xf.fontId] ?? sheet.styles.fonts[0];
      const fill = sheet.styles.fills[xf.fillId];

      // For merged cells, gather outer borders from top-left, top-right, bottom-left, bottom-right cells.
      const tlBorder = sheet.styles.borders[xf.borderId] ?? {};
      const trXf = sheet.styles.xfs[sheet.cellStyleIdx.get(`${r},${endC}`) ?? xfIdx] ?? xf;
      const blXf = sheet.styles.xfs[sheet.cellStyleIdx.get(`${endR},${c}`) ?? xfIdx] ?? xf;
      const brXf = sheet.styles.xfs[sheet.cellStyleIdx.get(`${endR},${endC}`) ?? xfIdx] ?? xf;
      const trBorder = sheet.styles.borders[trXf.borderId] ?? tlBorder;
      const blBorder = sheet.styles.borders[blXf.borderId] ?? tlBorder;
      const brBorder = sheet.styles.borders[brXf.borderId] ?? tlBorder;

      const bTop = tlBorder.top || trBorder.top;
      const bLeft = tlBorder.left || blBorder.left;
      const bRight = trBorder.right || brBorder.right || tlBorder.right;
      const bBottom = blBorder.bottom || brBorder.bottom || tlBorder.bottom;

      const gridFallback = sheet.showGridLines ? `${Math.max(0.5, 0.5 * scale).toFixed(2)}pt solid #D9D9D9` : "none";
      td.style.borderTop = bTop ? borderSideToCss(bTop, scale) : gridFallback;
      td.style.borderRight = bRight ? borderSideToCss(bRight, scale) : gridFallback;
      td.style.borderBottom = bBottom ? borderSideToCss(bBottom, scale) : gridFallback;
      td.style.borderLeft = bLeft ? borderSideToCss(bLeft, scale) : gridFallback;

      if (fill) {
        td.style.backgroundColor = fill;
      }

      td.style.fontFamily = fontStack(font.name);
      td.style.fontSize = `${Math.max(5.5, font.sizePt * scale).toFixed(2)}pt`;
      td.style.fontWeight = font.bold ? "700" : "400";
      td.style.fontStyle = font.italic ? "italic" : "normal";
      if (font.underline && font.strike) td.style.textDecoration = "underline line-through";
      else if (font.underline) td.style.textDecoration = "underline";
      else if (font.strike) td.style.textDecoration = "line-through";
      td.style.color = font.color;
      td.style.lineHeight = "1.18";

      // Horizontal & vertical alignment
      const hAlign = xf.align.horizontal;
      if (hAlign === "center" || hAlign === "centerContinuous") td.style.textAlign = "center";
      else if (hAlign === "right") td.style.textAlign = "right";
      else if (hAlign === "justify") td.style.textAlign = "justify";
      else if (hAlign === "left") td.style.textAlign = "left";
      else td.style.textAlign = sheet.cellIsNumeric.has(key) ? "right" : "left";

      const vAlign = xf.align.vertical || "bottom";
      td.style.verticalAlign = vAlign === "top" ? "top" : vAlign === "center" ? "middle" : "bottom";

      if (xf.align.indent > 0) {
        const indPt = xf.align.indent * 7 * scale;
        if (td.style.textAlign === "right") td.style.paddingRight = `${(3.8 * scale + indPt).toFixed(2)}pt`;
        else td.style.paddingLeft = `${(3.8 * scale + indPt).toFixed(2)}pt`;
      }

      const val = sheet.cellValues.get(key) ?? "";
      const hasNewline = val.includes("\n");
      if (xf.align.wrapText || hasNewline) {
        td.style.whiteSpace = "pre-wrap";
        td.style.wordBreak = "break-word";
      } else {
        td.style.whiteSpace = "nowrap";
      }

      const rich = sheet.cellRichRuns.get(key);
      if (rich && rich.length > 1) {
        for (const run of rich) {
          const span = document.createElement("span");
          span.textContent = run.text;
          if (run.font?.bold) span.style.fontWeight = "700";
          if (run.font?.italic) span.style.fontStyle = "italic";
          if (run.font?.underline) span.style.textDecoration = "underline";
          if (run.font?.color) span.style.color = run.font.color;
          if (run.font?.sizePt) span.style.fontSize = `${Math.max(5.5, run.font.sizePt * scale).toFixed(2)}pt`;
          if (run.font?.name) span.style.fontFamily = fontStack(run.font.name);
          td.appendChild(span);
        }
      } else if (val) {
        td.textContent = val;
      }

      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  }

  table.appendChild(tbody);
  return { table, colLeftPt, rowTopPt, totalWidthPt };
}

function attachOverlays(
  stage: HTMLElement,
  sheet: ParsedSheet,
  colLeftPt: Map<number, number>,
  rowTopPt: Map<number, number>,
  totalWidthPt: number,
  scale: number,
) {
  if (sheet.overlays.length === 0) return;

  const colOffsetPt = (col: number, offPt: number): number => {
    const base = colLeftPt.get(col);
    if (base !== undefined) return base + offPt * scale;
    if (col > sheet.c2) return totalWidthPt;
    return 0;
  };
  const rowOffsetPt = (row: number, offPt: number): number => {
    const base = rowTopPt.get(row);
    if (base !== undefined) return base + offPt * scale;
    // Estimate if anchored right after last visible row
    let y = 0;
    for (let r = sheet.r1; r < row; r++) {
      y += (sheet.rowHeightsPt.get(r) ?? sheet.defaultRowHeightPt) * scale;
    }
    return y + offPt * scale;
  };

  for (const ov of sheet.overlays) {
    if (!rowTopPt.has(ov.fromRow) && ov.fromRow < sheet.r1) continue;
    const leftPt = colOffsetPt(ov.fromCol, ov.fromColOffPt);
    const topPt = rowOffsetPt(ov.fromRow, ov.fromRowOffPt);
    let widthPt = ov.widthPt ? ov.widthPt * scale : 240 * scale;
    let heightPt = ov.heightPt ? ov.heightPt * scale : 160 * scale;

    if (ov.toCol !== undefined && ov.toRow !== undefined) {
      widthPt = Math.max(80, colOffsetPt(ov.toCol, ov.toColOffPt || 0) - leftPt);
      heightPt = Math.max(60, rowOffsetPt(ov.toRow, ov.toRowOffPt || 0) - topPt);
    }
    // Clamp width to remain inside sheet right boundary
    if (leftPt + widthPt > totalWidthPt + 2) {
      widthPt = Math.max(120, totalWidthPt - leftPt);
    }

    const wrap = document.createElement("div");
    wrap.style.position = "absolute";
    wrap.style.left = `${leftPt.toFixed(2)}pt`;
    wrap.style.top = `${topPt.toFixed(2)}pt`;
    wrap.style.width = `${widthPt.toFixed(2)}pt`;
    wrap.style.height = `${heightPt.toFixed(2)}pt`;
    wrap.style.zIndex = "2";

    if (ov.chart) {
      const pxW = widthPt * (96 / 72);
      const pxH = heightPt * (96 / 72);
      wrap.innerHTML = renderChartSvg(ov.chart, pxW, pxH);
      const svg = wrap.firstElementChild as SVGElement | null;
      if (svg) {
        svg.style.width = "100%";
        svg.style.height = "100%";
      }
      stage.appendChild(wrap);
    } else if (ov.imageDataUrl) {
      const img = document.createElement("img");
      img.src = ov.imageDataUrl;
      img.style.width = "100%";
      img.style.height = "100%";
      img.style.objectFit = "contain";
      img.style.display = "block";
      wrap.appendChild(img);
      stage.appendChild(wrap);
    }
  }
}

function renderSheetPages(sheet: ParsedSheet, wrapper: HTMLElement): number {
  const mergeByOrigin = new Map<string, MergeRange>();
  const coveredByMerge = new Set<string>();
  for (const m of sheet.merges) {
    if (m.r2 < sheet.r1 || m.r1 > sheet.r2 || m.c2 < sheet.c1 || m.c1 > sheet.c2) continue;
    const r1 = Math.max(m.r1, sheet.r1);
    const c1 = Math.max(m.c1, sheet.c1);
    const r2 = Math.min(m.r2, sheet.r2);
    const c2 = Math.min(m.c2, sheet.c2);
    mergeByOrigin.set(`${r1},${c1}`, { r1, c1, r2, c2 });
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r === r1 && c === c1) continue;
        coveredByMerge.add(`${r},${c}`);
      }
    }
  }

  const allRows: number[] = [];
  let rawTotalHeightPt = 0;
  for (let r = sheet.r1; r <= sheet.r2; r++) {
    const h = sheet.rowHeightsPt.get(r) ?? sheet.defaultRowHeightPt;
    if (h <= 0) continue;
    allRows.push(r);
    rawTotalHeightPt += h;
  }
  if (allRows.length === 0) return 0;

  let rawTotalWidthPt = 0;
  for (let c = sheet.c1; c <= sheet.c2; c++) {
    rawTotalWidthPt += sheet.colWidthsPt[c] ?? 56;
  }
  if (rawTotalWidthPt <= 0) return 0;

  const availW = sheet.pageWidthPt - sheet.marginLeftPt - sheet.marginRightPt;
  const availH = sheet.pageHeightPt - sheet.marginTopPt - sheet.marginBottomPt;

  // Determine uniform scale factor: always fit width cleanly onto 1 page, and also fit height
  // onto 1 page when Excel's fitToPage/fitToHeight=1 is set or content is close to 1 page tall.
  const scaleX = Math.min(1, availW / rawTotalWidthPt);
  const heightAfterWidthFit = rawTotalHeightPt * scaleX;
  const wantsSinglePage =
    (sheet.fitToPage && sheet.fitToHeight === 1) ||
    heightAfterWidthFit <= availH * 1.15;

  let scale = scaleX;
  if (!sheet.fitToPage && sheet.pageScalePct > 10 && sheet.pageScalePct < 100) {
    scale = Math.min(scaleX, sheet.pageScalePct / 100);
  }
  if (wantsSinglePage && heightAfterWidthFit > availH) {
    // Allow fitting down to 0.45x so 1-page Excel forms/sheets stay on 1 crisp page just like Excel.
    const neededY = (availH * 0.985) / rawTotalHeightPt;
    if (neededY >= 0.42) {
      scale = Math.min(scale, neededY);
    }
  }

  const makePageSection = (): { section: HTMLElement; stage: HTMLElement } => {
    const sec = document.createElement("section");
    sec.className = "xlsx-page";
    sec.style.width = `${sheet.pageWidthPt.toFixed(2)}pt`;
    sec.style.height = `${sheet.pageHeightPt.toFixed(2)}pt`;
    sec.style.minHeight = `${sheet.pageHeightPt.toFixed(2)}pt`;
    sec.style.padding = `${sheet.marginTopPt.toFixed(2)}pt ${sheet.marginRightPt.toFixed(2)}pt ${sheet.marginBottomPt.toFixed(2)}pt ${sheet.marginLeftPt.toFixed(2)}pt`;
    sec.style.boxSizing = "border-box";
    sec.style.background = "#ffffff";
    sec.style.position = "relative";
    sec.style.overflow = "hidden";
    sec.dataset.sheetName = sheet.name;

    const stage = document.createElement("div");
    stage.style.position = "relative";
    stage.style.margin = "0 auto";
    stage.style.width = `${(rawTotalWidthPt * scale).toFixed(2)}pt`;
    sec.appendChild(stage);
    wrapper.appendChild(sec);
    return { section: sec, stage };
  };

  // Single-page fast path (exact Excel Fit-to-1-Page)
  if (rawTotalHeightPt * scale <= availH + 2) {
    const { section, stage } = makePageSection();
    const { table, colLeftPt, rowTopPt, totalWidthPt } = buildSheetTableDom(
      sheet,
      allRows,
      scale,
      mergeByOrigin,
      coveredByMerge,
    );
    stage.appendChild(table);
    attachOverlays(stage, sheet, colLeftPt, rowTopPt, totalWidthPt, scale);

    // Measure actual rendered height in live DOM (text wrapping can grow a row slightly taller than ht)
    // and gently tighten scale once if it barely exceeds the page height.
    const maxStagePx = availH * (96 / 72);
    const actualPx = table.getBoundingClientRect().height;
    if (actualPx > maxStagePx + 1.5 && actualPx <= maxStagePx * 1.35) {
      const fixScale = scale * (maxStagePx / actualPx) * 0.985;
      stage.innerHTML = "";
      stage.style.width = `${(rawTotalWidthPt * fixScale).toFixed(2)}pt`;
      const rebuilt = buildSheetTableDom(sheet, allRows, fixScale, mergeByOrigin, coveredByMerge);
      stage.appendChild(rebuilt.table);
      attachOverlays(stage, sheet, rebuilt.colLeftPt, rebuilt.rowTopPt, rebuilt.totalWidthPt, fixScale);
    } else if (actualPx <= maxStagePx + 1.5) {
      // Fits cleanly on 1 page
      return 1;
    } else {
      // Truly tall sheet -> fall through to clean multi-page pagination
      section.remove();
      return renderMultiPageSheet(sheet, allRows, scale, availH, mergeByOrigin, coveredByMerge, wrapper);
    }
    return 1;
  }

  return renderMultiPageSheet(sheet, allRows, scale, availH, mergeByOrigin, coveredByMerge, wrapper);
}

function renderMultiPageSheet(
  sheet: ParsedSheet,
  allRows: number[],
  scale: number,
  availHPt: number,
  mergeByOrigin: Map<string, MergeRange>,
  coveredByMerge: Set<string>,
  wrapper: HTMLElement,
): number {
  // Determine repeat header rows for continuation pages (Print_Titles, or compact frozen header <= 4 rows)
  let repeatRows: number[] = [];
  if (sheet.printTitleRows) {
    const [tr1, tr2] = sheet.printTitleRows;
    repeatRows = allRows.filter((r) => r >= tr1 && r <= tr2);
  } else if (sheet.frozenRows > 0 && sheet.frozenRows <= 4) {
    repeatRows = allRows.slice(0, sheet.frozenRows);
  }
  const repeatSet = new Set(repeatRows);

  const pagesRows: number[][] = [];
  let curRows: number[] = [];
  let curHPt = 0;

  // Account for repeat header height on pages 2+
  const repeatHPt = repeatRows.reduce((s, r) => s + (sheet.rowHeightsPt.get(r) ?? sheet.defaultRowHeightPt) * scale, 0);

  for (const r of allRows) {
    const rHPt = (sheet.rowHeightsPt.get(r) ?? sheet.defaultRowHeightPt) * scale;
    if (curRows.length > 0 && curHPt + rHPt > availHPt - 4) {
      pagesRows.push(curRows);
      curRows = repeatRows.length > 0 && !repeatSet.has(r) ? [...repeatRows] : [];
      curHPt = curRows.length > 0 ? repeatHPt : 0;
    }
    curRows.push(r);
    curHPt += rHPt;
  }
  if (curRows.length > 0) pagesRows.push(curRows);

  let rawTotalWidthPt = 0;
  for (let c = sheet.c1; c <= sheet.c2; c++) {
    rawTotalWidthPt += sheet.colWidthsPt[c] ?? 56;
  }

  for (let pIdx = 0; pIdx < pagesRows.length; pIdx++) {
    const sec = document.createElement("section");
    sec.className = "xlsx-page";
    sec.style.width = `${sheet.pageWidthPt.toFixed(2)}pt`;
    sec.style.height = `${sheet.pageHeightPt.toFixed(2)}pt`;
    sec.style.minHeight = `${sheet.pageHeightPt.toFixed(2)}pt`;
    sec.style.padding = `${sheet.marginTopPt.toFixed(2)}pt ${sheet.marginRightPt.toFixed(2)}pt ${sheet.marginBottomPt.toFixed(2)}pt ${sheet.marginLeftPt.toFixed(2)}pt`;
    sec.style.boxSizing = "border-box";
    sec.style.background = "#ffffff";
    sec.style.position = "relative";
    sec.style.overflow = "hidden";
    sec.dataset.sheetName = sheet.name;

    const stage = document.createElement("div");
    stage.style.position = "relative";
    stage.style.margin = "0 auto";
    stage.style.width = `${(rawTotalWidthPt * scale).toFixed(2)}pt`;
    sec.appendChild(stage);
    wrapper.appendChild(sec);

    const { table, colLeftPt, rowTopPt, totalWidthPt } = buildSheetTableDom(
      sheet,
      pagesRows[pIdx],
      scale,
      mergeByOrigin,
      coveredByMerge,
    );
    stage.appendChild(table);
    attachOverlays(stage, sheet, colLeftPt, rowTopPt, totalWidthPt, scale);
  }

  return pagesRows.length;
}

/**
 * Parse and render all non-empty worksheets of an Excel (.xlsx/.xls) or CSV
 * file into page-sized <section class="xlsx-page"> elements inside `container`.
 */
export async function renderWorkbookToContainer(
  arrayBuffer: ArrayBuffer,
  fileName: string,
  container: HTMLElement,
): Promise<RenderedWorkbookInfo> {
  const XLSX = await import("xlsx");
  const wb = XLSX.read(arrayBuffer, { type: "array", cellDates: true });
  if (wb.SheetNames.length === 0) {
    throw new Error("No sheet found in this file.");
  }

  const isXlsxZip =
    fileName.toLowerCase().endsWith(".xlsx") ||
    (arrayBuffer.byteLength >= 4 &&
      new Uint8Array(arrayBuffer, 0, 2)[0] === 0x50 &&
      new Uint8Array(arrayBuffer, 0, 2)[1] === 0x4b);

  let sheets: ParsedSheet[] = [];
  if (isXlsxZip) {
    try {
      sheets = await parseXlsxWorkbook(arrayBuffer, wb);
    } catch (err) {
      console.warn("GK: OOXML style parse failed, falling back to SheetJS grid.", err);
    }
  }
  if (sheets.length === 0) {
    sheets = parseLegacyWorkbook(wb, XLSX);
  }
  if (sheets.length === 0) {
    throw new Error("This spreadsheet looks empty.");
  }

  container.innerHTML = "";
  const wrapper = document.createElement("div");
  wrapper.className = "xlsx-wrapper";
  container.appendChild(wrapper);

  let pageCount = 0;
  let rowCount = 0;
  for (const sheet of sheets) {
    pageCount += renderSheetPages(sheet, wrapper);
    rowCount += Math.max(0, sheet.r2 - sheet.r1 + 1);
  }

  return {
    sheetCount: sheets.length,
    pageCount,
    rowCount,
  };
}
