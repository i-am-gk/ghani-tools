const WORKER_SRC = "/pdf.worker.min.js";

type RawTextItem = {
  str: string;
  x: number;
  y: number;
  width: number;
  fontSize: number;
  fontName: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
};

export type PdfRun = {
  text: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
  fontSize: number;
};

export type PdfLine = {
  text: string;
  runs: PdfRun[];
  x: number;
  y: number;
  fontSize: number;
  indentPt: number;
  spaceBefore: boolean;
};

type StyleInfo = {
  fontFamily?: string;
};

function detectStyleFlags(fontName: string, style?: StyleInfo): { bold: boolean; italic: boolean; mono: boolean } {
  const combined = `${fontName} ${style?.fontFamily ?? ""}`.toLowerCase();
  return {
    bold: /\bbold\b|black|heavy|semibold|demibold|[-_]bd\b/.test(combined),
    italic: /italic|oblique|slant|[-_]it\b/.test(combined),
    mono: /mono|courier|consolas|menlo|dejavusansmono|liberationmono|inconsolata|code/.test(combined),
  };
}

function buildLineFromItems(items: RawTextItem[], minPageX: number): { text: string; runs: PdfRun[]; x: number; fontSize: number; indentPt: number } {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  const first = sorted[0];
  const avgFontSize = sorted.reduce((acc, it) => acc + it.fontSize, 0) / sorted.length;
  const indentPt = Math.max(0, first.x - minPageX);

  const runs: PdfRun[] = [];
  const textParts: string[] = [];

  // Preserve code/table indentation via leading spaces when text is noticeably indented.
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
      });
    }

    prevEnd = Math.max(prevEnd, item.x + Math.max(item.width, 0));
    prevEndedWithSpace = /\s$/.test(str);
  }

  return {
    text: textParts.join("").replace(/\s+$/, ""),
    runs,
    x: first.x,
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
      y: b.y,
      fontSize: built.fontSize,
      indentPt: built.indentPt,
      spaceBefore,
    });
  }
  return lines;
}

/** Extract structured lines with font and position info per page. */
export async function extractPdfStructuredPages(file: File): Promise<PdfLine[][]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;
  const data = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data }).promise;
  const pages: PdfLine[][] = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    try {
      await page.getOperatorList();
    } catch {
      // Operator list is optional — used only to resolve font bold/italic names.
    }
    const styles = (content.styles ?? {}) as Record<string, StyleInfo>;
    const items: RawTextItem[] = [];
    for (const raw of content.items) {
      if (!("str" in raw) || !("transform" in raw)) continue;
      const item = raw as { str: string; transform: number[]; width?: number; height?: number; fontName?: string };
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
      items.push({
        str: item.str,
        x: t[4],
        y: t[5],
        width: item.width ?? 0,
        fontSize,
        fontName: realFontName,
        ...flags,
      });
    }
    pages.push(groupIntoStructuredLines(items));
  }
  return pages;
}

/** Extract text as pages of lines: pages[i] is the list of lines on page i. */
export async function extractPdfPages(file: File): Promise<string[][]> {
  const structured = await extractPdfStructuredPages(file);
  return structured.map((lines) => {
    const out: string[] = [];
    for (const line of lines) {
      if (line.spaceBefore && out.length > 0) out.push("");
      out.push(line.text);
    }
    return out;
  });
}

/** Extract all text from a PDF file, in the browser. Lines kept as lines, pages separated by a blank line. */
export async function extractPdfText(file: File): Promise<string> {
  const pages = await extractPdfPages(file);
  return pages
    .filter((lines) => lines.length > 0)
    .map((lines) => lines.join("\n"))
    .join("\n\n");
}
