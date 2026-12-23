import {
  AlignmentType,
  BorderStyle,
  Document,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
  type IBorderOptions,
} from "docx";
import {
  extractPdfRichPages,
  type PdfRectBox,
  type PdfRichItem,
  type PdfRichPage,
  type PdfRuleLine,
} from "@/lib/pdf";

type VisualLine = {
  index: number;
  y: number;
  topY: number;
  bottomY: number;
  x: number;
  rightX: number;
  fontSize: number;
  items: PdfRichItem[];
  text: string;
  isMono: boolean;
};

type HSegment = {
  x1: number;
  x2: number;
  items: PdfRichItem[];
};

const ptToTwip = (pt: number) => Math.max(0, Math.round(pt * 20));

const NONE_BORDER: IBorderOptions = {
  style: BorderStyle.NONE,
  size: 0,
  color: "auto",
};

function buildVisualLines(items: PdfRichItem[]): VisualLine[] {
  const visible = items.filter((it) => it.str.trim() !== "");
  if (visible.length === 0) return [];

  const sorted = [...visible].sort((a, b) => b.y - a.y || a.x - b.x);
  const buckets: { y: number; fontSize: number; items: PdfRichItem[] }[] = [];

  for (const item of sorted) {
    const tol = Math.max(2, Math.min(item.fontSize, 14) * 0.42);
    const bucket = buckets.find((b) => Math.abs(b.y - item.y) <= Math.max(tol, b.fontSize * 0.32));
    if (bucket) {
      bucket.items.push(item);
    } else {
      buckets.push({ y: item.y, fontSize: item.fontSize, items: [item] });
    }
  }

  buckets.sort((a, b) => b.y - a.y);

  const lines: VisualLine[] = [];
  for (const b of buckets) {
    const lineItems = [...b.items].sort((a, b2) => a.x - b2.x);
    const first = lineItems[0];
    let rightX = first.x;
    let maxFs = 0;
    let sumFs = 0;
    for (const it of lineItems) {
      rightX = Math.max(rightX, it.x + Math.max(it.width, 0));
      if (it.fontSize > maxFs) maxFs = it.fontSize;
      sumFs += it.fontSize;
    }
    const avgFs = sumFs / lineItems.length;
    const text = joinItemsPlainText(lineItems);
    if (!text.trim()) continue;
    const isMono = lineItems.every((it) => it.mono || !it.str.trim());
    lines.push({
      index: lines.length,
      y: b.y,
      topY: b.y + maxFs * 0.85,
      bottomY: b.y - maxFs * 0.22,
      x: first.x,
      rightX,
      fontSize: avgFs,
      items: lineItems,
      text,
      isMono,
    });
  }
  return lines;
}

function joinItemsPlainText(items: PdfRichItem[]): string {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  let out = "";
  let prevEnd = sorted[0]?.x ?? 0;
  let prevSpace = false;
  for (let i = 0; i < sorted.length; i++) {
    const it = sorted[i];
    if (i > 0) {
      const gap = it.x - prevEnd;
      const charSize = Math.max(6, Math.min(it.fontSize, sorted[i - 1].fontSize));
      const startsSpace = /^\s/.test(it.str);
      if (!prevSpace && !startsSpace && gap > charSize * 0.16) {
        out += " ";
      }
    }
    out += it.str;
    prevEnd = Math.max(prevEnd, it.x + Math.max(it.width, 0));
    prevSpace = /\s$/.test(it.str);
  }
  return out.trim();
}

function splitLineIntoSegments(items: PdfRichItem[], gapThresholdPt?: number): HSegment[] {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  if (sorted.length === 0) return [];
  const segs: HSegment[] = [];
  let cur: HSegment = {
    x1: sorted[0].x,
    x2: sorted[0].x + Math.max(sorted[0].width, 0),
    items: [sorted[0]],
  };
  for (let i = 1; i < sorted.length; i++) {
    const it = sorted[i];
    const gap = it.x - cur.x2;
    const charSize = Math.max(6, Math.min(it.fontSize, sorted[i - 1].fontSize));
    const thresh = gapThresholdPt ?? Math.max(18, charSize * 2.1);
    if (gap >= thresh) {
      segs.push(cur);
      cur = { x1: it.x, x2: it.x + Math.max(it.width, 0), items: [it] };
    } else {
      cur.items.push(it);
      cur.x2 = Math.max(cur.x2, it.x + Math.max(it.width, 0));
    }
  }
  segs.push(cur);
  return segs;
}

type StyledRunSpec = {
  text: string;
  bold: boolean;
  italic: boolean;
  mono: boolean;
  fontFamily: string;
  color: string;
  sizeHalfPt: number;
};

function itemsToRunSpecs(items: PdfRichItem[], preserveMonoSpacing: boolean): StyledRunSpec[] {
  const sorted = [...items].sort((a, b) => a.x - b.x);
  const specs: StyledRunSpec[] = [];
  let prevEnd = sorted[0]?.x ?? 0;
  let prevSpace = false;

  for (let i = 0; i < sorted.length; i++) {
    const it = sorted[i];
    if (!it.str) continue;
    let sep = "";
    if (i > 0) {
      const gap = it.x - prevEnd;
      const charSize = Math.max(6, Math.min(it.fontSize, sorted[i - 1].fontSize));
      const startsSpace = /^\s/.test(it.str);
      if (preserveMonoSpacing && gap > charSize * 0.6) {
        const approxCharW = charSize * 0.55;
        const nSpaces = Math.max(1, Math.min(Math.round(gap / approxCharW), 16));
        sep = " ".repeat(nSpaces);
      } else if (!prevSpace && !startsSpace && gap > charSize * 0.16) {
        sep = " ";
      }
    }

    const chunk = sep + it.str;
    const sizeHalfPt = Math.round(Math.max(12, Math.min(it.fontSize * 2, 96)));
    const last = specs[specs.length - 1];
    if (
      last &&
      last.bold === it.bold &&
      last.italic === it.italic &&
      last.mono === it.mono &&
      last.fontFamily === it.fontFamily &&
      last.color === it.color &&
      Math.abs(last.sizeHalfPt - sizeHalfPt) <= 1
    ) {
      last.text += chunk;
    } else {
      specs.push({
        text: chunk,
        bold: it.bold,
        italic: it.italic,
        mono: it.mono,
        fontFamily: it.fontFamily,
        color: it.color,
        sizeHalfPt,
      });
    }

    prevEnd = Math.max(prevEnd, it.x + Math.max(it.width, 0));
    prevSpace = /\s$/.test(it.str);
  }
  return specs;
}

function specsToTextRuns(specs: StyledRunSpec[], leadingPad = ""): TextRun[] {
  const runs: TextRun[] = [];
  if (leadingPad && specs.length > 0) {
    const f = specs[0];
    runs.push(
      new TextRun({
        text: leadingPad,
        font: f.fontFamily,
        size: f.sizeHalfPt,
        color: f.color,
      }),
    );
  }
  for (const s of specs) {
    runs.push(
      new TextRun({
        text: s.text,
        bold: s.bold || undefined,
        italics: s.italic || undefined,
        font: s.fontFamily,
        size: s.sizeHalfPt,
        color: s.color,
      }),
    );
  }
  return runs;
}

function mergeRules(rules: PdfRuleLine[]): PdfRuleLine[] {
  const hRules = rules.filter((r) => r.dir === "H").sort((a, b) => b.y1 - a.y1 || a.x1 - b.x1);
  const vRules = rules.filter((r) => r.dir === "V").sort((a, b) => a.x1 - b.x1 || a.y1 - b.y1);

  const mergedH: PdfRuleLine[] = [];
  for (const r of hRules) {
    const prev = mergedH[mergedH.length - 1];
    if (
      prev &&
      Math.abs(prev.y1 - r.y1) <= 2.2 &&
      prev.color === r.color &&
      r.x1 <= prev.x2 + 4
    ) {
      prev.x2 = Math.max(prev.x2, r.x2);
      prev.thickness = Math.max(prev.thickness, r.thickness);
    } else {
      mergedH.push({ ...r });
    }
  }

  const mergedV: PdfRuleLine[] = [];
  for (const r of vRules) {
    const prev = mergedV[mergedV.length - 1];
    if (
      prev &&
      Math.abs(prev.x1 - r.x1) <= 2.2 &&
      prev.color === r.color &&
      r.y1 <= prev.y2 + 4
    ) {
      prev.y2 = Math.max(prev.y2, r.y2);
      prev.thickness = Math.max(prev.thickness, r.thickness);
    } else {
      mergedV.push({ ...r });
    }
  }

  return [...mergedH, ...mergedV];
}

function deduplicateRects(rects: PdfRectBox[]): PdfRectBox[] {
  // Keep larger outer rects when a PDF draws an inner paragraph rect inside an identically colored cell rect.
  const sorted = [...rects].sort(
    (a, b) => (b.x2 - b.x1) * (b.y2 - b.y1) - (a.x2 - a.x1) * (a.y2 - a.y1),
  );
  const kept: PdfRectBox[] = [];
  for (const r of sorted) {
    const isInnerDuplicate = kept.some(
      (k) =>
        k.color === r.color &&
        r.x1 >= k.x1 - 1.5 &&
        r.x2 <= k.x2 + 1.5 &&
        r.y1 >= k.y1 - 1.5 &&
        r.y2 <= k.y2 + 1.5,
    );
    if (!isInnerDuplicate) kept.push(r);
  }
  return kept;
}

function clusterValues(vals: number[], tol = 6): number[] {
  if (vals.length === 0) return [];
  const sorted = [...vals].sort((a, b) => a - b);
  const groups: number[][] = [[sorted[0]]];
  for (let i = 1; i < sorted.length; i++) {
    const g = groups[groups.length - 1];
    if (sorted[i] - g[g.length - 1] <= tol) {
      g.push(sorted[i]);
    } else {
      groups.push([sorted[i]]);
    }
  }
  return groups.map((g) => g.reduce((a, b) => a + b, 0) / g.length);
}

function detectAlignment(
  x1: number,
  x2: number,
  boundsLeft: number,
  boundsRight: number,
): (typeof AlignmentType)[keyof typeof AlignmentType] {
  const width = x2 - x1;
  const boundsW = boundsRight - boundsLeft;
  if (boundsW <= 20 || width >= boundsW * 0.88) return AlignmentType.LEFT;

  const leftGap = x1 - boundsLeft;
  const rightGap = boundsRight - x2;
  const centerDiff = Math.abs((x1 + x2) / 2 - (boundsLeft + boundsRight) / 2);

  if (centerDiff <= Math.max(8, boundsW * 0.03) && leftGap >= 10 && rightGap >= 10) {
    return AlignmentType.CENTER;
  }
  if (rightGap <= 10 && leftGap >= Math.max(24, boundsW * 0.12)) {
    return AlignmentType.RIGHT;
  }
  return AlignmentType.LEFT;
}

type TableRegion = {
  kind: "table";
  topY: number;
  bottomY: number;
  leftX: number;
  rightX: number;
  colEdges: number[];
  rowBands: { topY: number; bottomY: number; lines: VisualLine[] }[];
  lineIndices: Set<number>;
};

type BoxRegion = {
  kind: "box";
  topY: number;
  bottomY: number;
  rect: PdfRectBox;
  lines: VisualLine[];
  lineIndices: Set<number>;
};

function findGraphicsTables(
  lines: VisualLine[],
  rects: PdfRectBox[],
  rules: PdfRuleLine[],
  contentWidth: number,
): TableRegion[] {
  const hRules = rules.filter((r) => r.dir === "H" && r.x2 - r.x1 >= Math.min(120, contentWidth * 0.35));
  const vRules = rules.filter((r) => r.dir === "V");

  // Build candidate graphic items with Y-intervals for clustering into table bands.
  type GInterval = { y1: number; y2: number; x1: number; x2: number };
  const gItems: GInterval[] = [];
  for (const r of rects) {
    if (r.x2 - r.x1 >= 30 && r.y2 - r.y1 >= 9) {
      gItems.push({ y1: r.y1, y2: r.y2, x1: r.x1, x2: r.x2 });
    }
  }
  for (const hr of hRules) {
    gItems.push({ y1: hr.y1 - 1, y2: hr.y1 + 1, x1: hr.x1, x2: hr.x2 });
  }
  for (const vr of vRules) {
    if (vr.y2 - vr.y1 >= 14) {
      gItems.push({ y1: vr.y1, y2: vr.y2, x1: vr.x1, x2: vr.x2 });
    }
  }
  if (gItems.length === 0) return [];

  // Sort top-to-bottom and merge graphic elements belonging to the same table region
  // (overlapping or within 26pt vertically, which bridges alternating unshaded table rows!).
  gItems.sort((a, b) => b.y2 - a.y2);
  const clusters: GInterval[] = [];
  for (const gi of gItems) {
    const match = clusters.find((c) => {
      if (!(gi.y2 >= c.y1 - 28 && gi.y1 <= c.y2 + 28)) return false;
      if (gi.x2 - gi.x1 < 5) return gi.x1 >= c.x1 - 6 && gi.x1 <= c.x2 + 6;
      if (c.x2 - c.x1 < 5) return c.x1 >= gi.x1 - 6 && c.x1 <= gi.x2 + 6;
      return Math.min(c.x2, gi.x2) - Math.max(c.x1, gi.x1) >= 20;
    });
    if (match) {
      match.y1 = Math.min(match.y1, gi.y1);
      match.y2 = Math.max(match.y2, gi.y2);
      match.x1 = Math.min(match.x1, gi.x1);
      match.x2 = Math.max(match.x2, gi.x2);
    } else {
      clusters.push({ ...gi });
    }
  }

  const tables: TableRegion[] = [];
  for (const cl of clusters) {
    const clLines = lines.filter((l) => l.y >= cl.y1 - 4 && l.y <= cl.y2 + 4 && l.x >= cl.x1 - 12 && l.rightX <= cl.x2 + 12);
    if (clLines.length < 2) continue;

    // Collect column boundary hints from vertical rules and side-by-side rects inside this cluster.
    const clRects = rects.filter((r) => r.y2 >= cl.y1 - 3 && r.y1 <= cl.y2 + 3 && r.x2 >= cl.x1 - 3 && r.x1 <= cl.x2 + 3);
    const clVRules = vRules.filter((v) => v.y2 >= cl.y1 - 3 && v.y1 <= cl.y2 + 3 && v.x1 >= cl.x1 - 3 && v.x1 <= cl.x2 + 3);
    const clHRules = hRules.filter((h) => h.y1 >= cl.y1 - 3 && h.y1 <= cl.y2 + 3 && h.x2 >= cl.x1 - 3 && h.x1 <= cl.x2 + 3);

    const rawColBoundaries: number[] = [cl.x1, cl.x2];
    for (const vr of clVRules) rawColBoundaries.push(vr.x1);
    for (const r of clRects) {
      if (r.x2 - r.x1 < (cl.x2 - cl.x1) * 0.92) {
        rawColBoundaries.push(r.x1, r.x2);
      }
    }

    let colEdges = clusterValues(rawColBoundaries, 6);

    // If graphics didn't define internal column dividers (e.g. full-width alternating row bands),
    // infer column boundaries from multi-segment text lines inside the cluster.
    if (colEdges.length < 3) {
      const segStarts: number[] = [];
      let multiColCount = 0;
      for (const l of clLines) {
        const segs = splitLineIntoSegments(l.items, Math.max(14, l.fontSize * 1.8));
        if (segs.length >= 2) {
          multiColCount++;
          for (let s = 1; s < segs.length; s++) segStarts.push(segs[s].x1);
        }
      }
      if (multiColCount >= 2 && segStarts.length >= 2) {
        const inferredInternal = clusterValues(segStarts, 12).map((x) => Math.max(cl.x1 + 20, x - 6));
        colEdges = clusterValues([cl.x1, ...inferredInternal, cl.x2], 8);
      }
    }

    // Must have at least 2 columns to be a multi-column table.
    if (colEdges.length < 3) continue;

    // Verify at least 2 lines actually populate >1 column (avoids false positives on headings with underlines).
    let linesWith2Cols = 0;
    for (const l of clLines) {
      const colsHit = new Set<number>();
      for (const it of l.items) {
        const cx = it.x + Math.min(it.width / 2, 12);
        let cIdx = colEdges.length - 2;
        for (let c = 0; c < colEdges.length - 1; c++) {
          if (cx < colEdges[c + 1]) {
            cIdx = c;
            break;
          }
        }
        colsHit.add(cIdx);
      }
      if (colsHit.size >= 2) linesWith2Cols++;
    }
    if (linesWith2Cols < 2) continue;

    // Build row bands using horizontal rules and rect Y-edges inside this cluster!
    const rawRowEdges: number[] = [cl.y1, cl.y2];
    for (const hr of clHRules) {
      if (hr.x2 - hr.x1 >= (cl.x2 - cl.x1) * 0.5) rawRowEdges.push(hr.y1);
    }
    for (const r of clRects) {
      rawRowEdges.push(r.y1, r.y2);
    }
    const rowEdges = clusterValues(rawRowEdges, 3.5).sort((a, b) => b - a); // top-to-bottom

    const rowBands: { topY: number; bottomY: number; lines: VisualLine[] }[] = [];
    if (rowEdges.length >= 3) {
      for (let r = 0; r < rowEdges.length - 1; r++) {
        const topY = rowEdges[r];
        const bottomY = rowEdges[r + 1];
        if (topY - bottomY < 6) continue;
        const rLines = clLines.filter((l) => l.y <= topY + 2 && l.y >= bottomY - 2);
        if (rLines.length > 0) {
          // If a band has multiple lines with large gaps and NO horizontal divider between them
          // (e.g. an unshaded band spanning 2 consecutive rows), split by line if each line populates 2+ cols.
          const allMultiCol =
            rLines.length >= 2 &&
            rLines.every((rl) => {
              const hit = new Set<number>();
              for (const it of rl.items) {
                const cx = it.x + Math.min(it.width / 2, 12);
                let ci = colEdges.length - 2;
                for (let c = 0; c < colEdges.length - 1; c++) {
                  if (cx < colEdges[c + 1]) {
                    ci = c;
                    break;
                  }
                }
                hit.add(ci);
              }
              return hit.size >= 2;
            });
          const hasExplicitDividersForEveryLine = rLines.length === 1;
          if (!hasExplicitDividersForEveryLine && allMultiCol && rLines.length >= 2) {
            const step = (topY - bottomY) / rLines.length;
            rLines.forEach((rl, idx) => {
              rowBands.push({
                topY: topY - idx * step,
                bottomY: topY - (idx + 1) * step,
                lines: [rl],
              });
            });
          } else {
            rowBands.push({ topY, bottomY, lines: rLines });
          }
        }
      }
    }

    // Fallback: 1 row per line if graphics didn't divide rows cleanly
    const assignedCount = rowBands.reduce((s, rb) => s + rb.lines.length, 0);
    if (rowBands.length === 0 || assignedCount < clLines.length * 0.7) {
      rowBands.length = 0;
      for (const l of clLines) {
        rowBands.push({ topY: l.topY + 2, bottomY: l.bottomY - 2, lines: [l] });
      }
    }

    const lineIndices = new Set<number>();
    for (const rb of rowBands) for (const l of rb.lines) lineIndices.add(l.index);

    tables.push({
      kind: "table",
      topY: cl.y2,
      bottomY: cl.y1,
      leftX: colEdges[0],
      rightX: colEdges[colEdges.length - 1],
      colEdges,
      rowBands,
      lineIndices,
    });
  }

  return tables;
}

function findShadedBoxes(
  lines: VisualLine[],
  rects: PdfRectBox[],
  consumed: Set<number>,
  contentWidth: number,
): BoxRegion[] {
  const boxes: BoxRegion[] = [];
  const candidates = rects
    .filter((r) => r.x2 - r.x1 >= contentWidth * 0.45 && r.y2 - r.y1 >= 18)
    .sort((a, b) => b.y2 - a.y2);

  for (const r of candidates) {
    const inside = lines.filter(
      (l) => !consumed.has(l.index) && l.y >= r.y1 - 2 && l.y <= r.y2 + 2 && l.x >= r.x1 - 6 && l.rightX <= r.x2 + 6,
    );
    if (inside.length === 0) continue;
    const idxs = new Set(inside.map((l) => l.index));
    idxs.forEach((id) => consumed.add(id));
    boxes.push({
      kind: "box",
      topY: r.y2,
      bottomY: r.y1,
      rect: r,
      lines: inside,
      lineIndices: idxs,
    });
  }
  return boxes;
}

function findBorderlessTables(
  lines: VisualLine[],
  consumed: Set<number>,
  leftMargin: number,
  rightMargin: number,
): TableRegion[] {
  const tables: TableRegion[] = [];
  let i = 0;
  while (i < lines.length) {
    if (consumed.has(lines[i].index) || lines[i].isMono) {
      i++;
      continue;
    }
    const segs0 = splitLineIntoSegments(lines[i].items, Math.max(24, lines[i].fontSize * 2.5));
    if (segs0.length < 2) {
      i++;
      continue;
    }

    // Collect consecutive multi-column lines with compatible column count and reasonable Y gap.
    const run: { line: VisualLine; segs: HSegment[] }[] = [{ line: lines[i], segs: segs0 }];
    let j = i + 1;
    while (j < lines.length) {
      const ln = lines[j];
      if (consumed.has(ln.index) || ln.isMono) break;
      const yGap = run[run.length - 1].line.y - ln.y;
      if (yGap > Math.max(ln.fontSize, 10) * 2.8) break;
      const segs = splitLineIntoSegments(ln.items, Math.max(24, ln.fontSize * 2.5));
      if (segs.length < 2) break;
      run.push({ line: ln, segs });
      j++;
    }

    if (run.length >= 2) {
      const colStarts = clusterValues(
        run.flatMap((r) => r.segs.slice(1).map((s) => s.x1)),
        16,
      );
      if (colStarts.length >= 1 && colStarts.length <= 6) {
        const leftX = Math.min(leftMargin, ...run.map((r) => r.line.x));
        const rightX = Math.max(rightMargin, ...run.map((r) => r.line.rightX));
        const colEdges = [leftX, ...colStarts.map((x) => x - 6), rightX];
        const lineIndices = new Set(run.map((r) => r.line.index));
        lineIndices.forEach((id) => consumed.add(id));
        tables.push({
          kind: "table",
          topY: run[0].line.topY,
          bottomY: run[run.length - 1].line.bottomY,
          leftX,
          rightX,
          colEdges,
          rowBands: run.map((r) => ({
            topY: r.line.topY + 2,
            bottomY: r.line.bottomY - 2,
            lines: [r.line],
          })),
          lineIndices,
        });
        i = j;
        continue;
      }
    }
    i++;
  }
  return tables;
}

function sampleCellFill(
  cx1: number,
  cx2: number,
  cy1: number,
  cy2: number,
  rects: PdfRectBox[],
): string | undefined {
  const midX = (cx1 + cx2) / 2;
  const midY = (cy1 + cy2) / 2;
  // Prefer the smallest non-white rect covering the cell midpoint
  let best: PdfRectBox | null = null;
  let bestArea = Infinity;
  for (const r of rects) {
    if (midX >= r.x1 - 2 && midX <= r.x2 + 2 && midY >= r.y1 - 2 && midY <= r.y2 + 2) {
      const area = (r.x2 - r.x1) * (r.y2 - r.y1);
      if (area < bestArea) {
        bestArea = area;
        best = r;
      }
    }
  }
  return best && best.color !== "FFFFFF" ? best.color : undefined;
}

function sampleBorder(
  dir: "H" | "V",
  pos: number,
  spanStart: number,
  spanEnd: number,
  rules: PdfRuleLine[],
): IBorderOptions {
  const tol = 3.5;
  const minOverlap = Math.min(10, (spanEnd - spanStart) * 0.35);
  let best: PdfRuleLine | null = null;
  for (const r of rules) {
    if (r.dir !== dir) continue;
    if (dir === "H") {
      if (Math.abs(r.y1 - pos) > tol) continue;
      const overlap = Math.min(r.x2, spanEnd) - Math.max(r.x1, spanStart);
      if (overlap >= minOverlap && (!best || r.thickness > best.thickness)) best = r;
    } else {
      if (Math.abs(r.x1 - pos) > tol) continue;
      const overlap = Math.min(r.y2, spanEnd) - Math.max(r.y1, spanStart);
      if (overlap >= minOverlap && (!best || r.thickness > best.thickness)) best = r;
    }
  }
  if (!best) return NONE_BORDER;
  return {
    style: BorderStyle.SINGLE,
    color: best.color,
    size: Math.max(4, Math.min(36, Math.round(best.thickness * 8))),
  };
}

function shouldMergeWrappedLines(
  prev: VisualLine,
  next: VisualLine,
  contentRight: number,
  bodyFontSize: number,
): boolean {
  if (prev.isMono || next.isMono) return false;
  if (prev.fontSize > bodyFontSize + 1.8 || next.fontSize > bodyFontSize + 1.8) return false;
  // Must share nearly the same left edge (within 3pt) or hanging indent
  if (Math.abs(prev.x - next.x) > 3.5) return false;
  const yGap = prev.y - next.y;
  if (yGap <= 0 || yGap > Math.max(prev.fontSize, next.fontSize) * 1.55) return false;
  // Previous line must have reached fairly close to the right margin (i.e., genuinely wrapped)
  const rightSlack = contentRight - prev.rightX;
  if (rightSlack > Math.max(65, prev.fontSize * 7)) return false;
  // Don't merge if next line starts a new labeled Q&A item, bullet, or numbered heading
  const nextFirst = next.items[0];
  const nextTrim = next.text.trim();
  if (/^(?:[•◦▪▫–—-]\s|\d+\.\s|Q:|Answer:|Follow-up\b|Marking:|Ask:|Expected:|TODO\s+\d+)/i.test(nextTrim)) {
    return false;
  }
  if (nextFirst?.bold && !prev.items[prev.items.length - 1]?.bold && /^[A-Z][A-Za-z0-9\s-]{0,24}:/.test(nextTrim)) {
    return false;
  }
  return true;
}

function buildTableElement(
  tbl: TableRegion,
  rects: PdfRectBox[],
  rules: PdfRuleLine[],
  pageBreakFirst: boolean,
): Table {
  const colWidthsTwip: number[] = [];
  for (let c = 0; c < tbl.colEdges.length - 1; c++) {
    colWidthsTwip.push(Math.max(400, ptToTwip(tbl.colEdges[c + 1] - tbl.colEdges[c])));
  }
  const totalWidthTwip = colWidthsTwip.reduce((a, b) => a + b, 0);

  const rows: TableRow[] = tbl.rowBands.map((band, rIdx) => {
    const numCols = tbl.colEdges.length - 1;
    const cellLines: VisualLine[][] = Array.from({ length: numCols }, () => []);

    for (const line of band.lines) {
      // Split line items into their respective columns
      const colBuckets: PdfRichItem[][] = Array.from({ length: numCols }, () => []);
      for (const it of line.items) {
        const probeX = it.x + Math.min(it.width * 0.25, 8);
        let cIdx = numCols - 1;
        for (let c = 0; c < numCols; c++) {
          if (probeX < tbl.colEdges[c + 1] - 1) {
            cIdx = c;
            break;
          }
        }
        colBuckets[cIdx].push(it);
      }
      for (let c = 0; c < numCols; c++) {
        if (colBuckets[c].length > 0) {
          const items = colBuckets[c].sort((a, b) => a.x - b.x);
          const rightX = items.reduce((m, it) => Math.max(m, it.x + Math.max(it.width, 0)), items[0].x);
          const avgFs = items.reduce((s, it) => s + it.fontSize, 0) / items.length;
          cellLines[c].push({
            index: line.index,
            y: line.y,
            topY: line.topY,
            bottomY: line.bottomY,
            x: items[0].x,
            rightX,
            fontSize: avgFs,
            items,
            text: joinItemsPlainText(items),
            isMono: items.every((it) => it.mono || !it.str.trim()),
          });
        }
      }
    }

    const cells: TableCell[] = [];
    for (let c = 0; c < numCols; c++) {
      const cx1 = tbl.colEdges[c];
      const cx2 = tbl.colEdges[c + 1];
      const fill = sampleCellFill(cx1, cx2, band.bottomY, band.topY, rects);
      const bTop = sampleBorder("H", band.topY, cx1, cx2, rules);
      const bBottom = sampleBorder("H", band.bottomY, cx1, cx2, rules);
      const bLeft = sampleBorder("V", cx1, band.bottomY, band.topY, rules);
      const bRight = sampleBorder("V", cx2, band.bottomY, band.topY, rules);

      const cLines = cellLines[c];
      const cellParagraphs: Paragraph[] = [];
      if (cLines.length === 0) {
        cellParagraphs.push(
          new Paragraph({
            pageBreakBefore: pageBreakFirst && rIdx === 0 && c === 0 ? true : undefined,
            spacing: { before: 0, after: 0 },
            children: [new TextRun("")],
          }),
        );
      } else {
        // Merge wrapped lines inside the same cell into a single flowing paragraph
        const mergedSpecs: StyledRunSpec[] = [];
        cLines.forEach((cl, lIdx) => {
          const specs = itemsToRunSpecs(cl.items, cl.isMono);
          if (lIdx > 0 && specs.length > 0 && mergedSpecs.length > 0) {
            const prevLast = mergedSpecs[mergedSpecs.length - 1];
            if (!/\s$/.test(prevLast.text) && !/^\s/.test(specs[0].text)) {
              prevLast.text += " ";
            }
          }
          mergedSpecs.push(...specs);
        });
        const align = detectAlignment(
          Math.min(...cLines.map((cl) => cl.x)),
          Math.max(...cLines.map((cl) => cl.rightX)),
          cx1,
          cx2,
        );
        cellParagraphs.push(
          new Paragraph({
            pageBreakBefore: pageBreakFirst && rIdx === 0 && c === 0 ? true : undefined,
            alignment: align,
            spacing: { before: 0, after: 0, line: 250 },
            children: specsToTextRuns(mergedSpecs),
          }),
        );
      }

      cells.push(
        new TableCell({
          width: { size: colWidthsTwip[c], type: WidthType.DXA },
          verticalAlign: VerticalAlign.CENTER,
          shading: fill ? { type: ShadingType.CLEAR, color: "auto", fill } : undefined,
          borders: {
            top: bTop,
            bottom: bBottom,
            left: bLeft,
            right: bRight,
          },
          margins: { top: 55, bottom: 55, left: 90, right: 90 },
          children: cellParagraphs,
        }),
      );
    }

    return new TableRow({
      cantSplit: true,
      tableHeader: rIdx === 0,
      children: cells,
    });
  });

  return new Table({
    width: { size: totalWidthTwip, type: WidthType.DXA },
    columnWidths: colWidthsTwip,
    layout: TableLayoutType.FIXED,
    rows,
  });
}

function buildBoxElement(
  box: BoxRegion,
  rules: PdfRuleLine[],
  bodyFontSize: number,
  pageBreakFirst: boolean,
): Table {
  const { rect, lines } = box;
  const widthTwip = Math.max(1200, ptToTwip(rect.x2 - rect.x1));
  const bTop = sampleBorder("H", rect.y2, rect.x1, rect.x2, rules);
  const bBottom = sampleBorder("H", rect.y1, rect.x1, rect.x2, rules);
  const bLeft = sampleBorder("V", rect.x1, rect.y1, rect.y2, rules);
  const bRight = sampleBorder("V", rect.x2, rect.y1, rect.y2, rules);

  // Merge wrapped prose lines inside callout boxes while keeping distinct title/subtitle lines separate.
  const groups: VisualLine[][] = [];
  for (const ln of lines) {
    const prevGrp = groups[groups.length - 1];
    const prev = prevGrp?.[prevGrp.length - 1];
    if (prev && shouldMergeWrappedLines(prev, ln, rect.x2 - 8, bodyFontSize)) {
      prevGrp.push(ln);
    } else {
      groups.push([ln]);
    }
  }

  const children: Paragraph[] = groups.map((grp, gIdx) => {
    const mergedSpecs: StyledRunSpec[] = [];
    grp.forEach((ln, idx) => {
      const specs = itemsToRunSpecs(ln.items, ln.isMono);
      if (idx > 0 && specs.length > 0 && mergedSpecs.length > 0) {
        const last = mergedSpecs[mergedSpecs.length - 1];
        if (!/\s$/.test(last.text) && !/^\s/.test(specs[0].text)) last.text += " ";
      }
      mergedSpecs.push(...specs);
    });
    const align = detectAlignment(
      Math.min(...grp.map((l) => l.x)),
      Math.max(...grp.map((l) => l.rightX)),
      rect.x1,
      rect.x2,
    );
    return new Paragraph({
      pageBreakBefore: pageBreakFirst && gIdx === 0 ? true : undefined,
      alignment: align,
      spacing: { before: gIdx === 0 ? 0 : 40, after: gIdx === groups.length - 1 ? 0 : 40, line: 255 },
      children: specsToTextRuns(mergedSpecs),
    });
  });

  return new Table({
    width: { size: widthTwip, type: WidthType.DXA },
    columnWidths: [widthTwip],
    layout: TableLayoutType.FIXED,
    rows: [
      new TableRow({
        cantSplit: true,
        children: [
          new TableCell({
            width: { size: widthTwip, type: WidthType.DXA },
            shading: { type: ShadingType.CLEAR, color: "auto", fill: rect.color },
            borders: {
              top: bTop,
              bottom: bBottom,
              left: bLeft,
              right: bRight,
            },
            margins: { top: 90, bottom: 90, left: 140, right: 140 },
            children,
          }),
        ],
      }),
    ],
  });
}

function findDominantBodyMetrics(pages: PdfRichPage[]): { fontFamily: string; fontSize: number } {
  const familyCounts = new Map<string, number>();
  const sizeCounts = new Map<number, number>();
  for (const p of pages) {
    for (const it of p.items) {
      const len = it.str.trim().length;
      if (len === 0 || it.mono) continue;
      familyCounts.set(it.fontFamily, (familyCounts.get(it.fontFamily) || 0) + len);
      const fs = Math.round(it.fontSize * 2) / 2;
      sizeCounts.set(fs, (sizeCounts.get(fs) || 0) + len);
    }
  }
  let bestFont = "Calibri";
  let maxFontCount = 0;
  familyCounts.forEach((count, name) => {
    if (count > maxFontCount) {
      maxFontCount = count;
      bestFont = name;
    }
  });
  let bestSize = 10;
  let maxSizeCount = 0;
  sizeCounts.forEach((count, sz) => {
    if (count > maxSizeCount) {
      maxSizeCount = count;
      bestSize = sz;
    }
  });
  return { fontFamily: bestFont, fontSize: bestSize };
}

function computePageMargins(pages: PdfRichPage[]): {
  widthPt: number;
  heightPt: number;
  leftPt: number;
  rightPt: number;
  topPt: number;
  bottomPt: number;
} {
  const widthPt = pages[0]?.widthPt || 612;
  const heightPt = pages[0]?.heightPt || 792;
  let minX = Infinity;
  let maxRightX = 0;
  let maxTopY = 0;
  let minBottomY = Infinity;

  for (const p of pages) {
    for (const it of p.items) {
      if (!it.str.trim()) continue;
      if (it.x > 12 && it.x < p.widthPt * 0.45) minX = Math.min(minX, it.x);
      const rx = it.x + Math.max(it.width, 0);
      if (rx < p.widthPt - 12 && rx > p.widthPt * 0.55) maxRightX = Math.max(maxRightX, rx);
      maxTopY = Math.max(maxTopY, it.y + it.fontSize * 0.85);
      minBottomY = Math.min(minBottomY, it.y - it.fontSize * 0.2);
    }
    for (const r of p.rects) {
      if (r.x1 > 12 && r.x1 < p.widthPt * 0.45) minX = Math.min(minX, r.x1);
      if (r.x2 < p.widthPt - 12 && r.x2 > p.widthPt * 0.55) maxRightX = Math.max(maxRightX, r.x2);
    }
  }

  const leftPt = Number.isFinite(minX) ? Math.max(24, Math.min(68, minX - 6)) : 42;
  const rightPt = maxRightX > 0 ? Math.max(24, Math.min(68, widthPt - maxRightX - 6)) : leftPt;
  const topPt = maxTopY > 0 ? Math.max(20, Math.min(58, heightPt - maxTopY - 8)) : 36;
  const bottomPt = Number.isFinite(minBottomY) ? Math.max(20, Math.min(58, minBottomY - 8)) : 36;

  return { widthPt, heightPt, leftPt, rightPt, topPt, bottomPt };
}

export type PdfToDocxResult = {
  blob: Blob;
  pages: number;
  lines: number;
  tables: number;
};

/**
 * Convert a text-based PDF into a styled, editable .docx Word document preserving
 * page size, margins, font families, RGB text colors, alignment, indentation,
 * monospace blocks, shaded callouts/banners, and multi-column tables.
 */
export async function convertPdfToDocx(file: File): Promise<PdfToDocxResult> {
  const richPages = await extractPdfRichPages(file);
  const allVisualLines = richPages.map((p) => buildVisualLines(p.items));
  const totalLines = allVisualLines.reduce((sum, ls) => sum + ls.length, 0);
  if (totalLines === 0) {
    throw new Error("No text found — this PDF may be a scanned image. Try Image to Text instead.");
  }

  const { fontFamily: defaultFont, fontSize: bodyFontSize } = findDominantBodyMetrics(richPages);
  const pageMetrics = computePageMargins(richPages);
  const contentLeft = pageMetrics.leftPt;
  const contentRight = pageMetrics.widthPt - pageMetrics.rightPt;
  const contentWidth = Math.max(200, contentRight - contentLeft);

  const docChildren: (Paragraph | Table)[] = [];
  let totalTables = 0;

  for (let pIdx = 0; pIdx < richPages.length; pIdx++) {
    const page = richPages[pIdx];
    const lines = allVisualLines[pIdx];
    if (lines.length === 0) continue;

    const rules = mergeRules(page.rules);
    const rects = deduplicateRects(page.rects);
    const consumed = new Set<number>();

    // 1) Detect graphics-backed tables (with rules/shading), shaded boxes/banners, and borderless tables.
    const gTables = findGraphicsTables(lines, rects, rules, contentWidth);
    for (const t of gTables) t.lineIndices.forEach((id) => consumed.add(id));
    const boxes = findShadedBoxes(lines, rects, consumed, contentWidth);
    const bTables = findBorderlessTables(lines, consumed, contentLeft, contentRight);

    type PageBlock =
      | TableRegion
      | BoxRegion
      | { kind: "para"; topY: number; bottomY: number; lines: VisualLine[] };

    const blocks: PageBlock[] = [...gTables, ...boxes, ...bTables];

    // 2) Group remaining normal lines into flowing paragraphs (merging soft-wrapped lines).
    const remaining = lines.filter((l) => !consumed.has(l.index));
    let curGroup: VisualLine[] | null = null;
    for (const ln of remaining) {
      if (
        curGroup &&
        shouldMergeWrappedLines(curGroup[curGroup.length - 1], ln, contentRight, bodyFontSize)
      ) {
        curGroup.push(ln);
      } else {
        if (curGroup) {
          blocks.push({
            kind: "para",
            topY: curGroup[0].topY,
            bottomY: curGroup[curGroup.length - 1].bottomY,
            lines: curGroup,
          });
        }
        curGroup = [ln];
      }
    }
    if (curGroup) {
      blocks.push({
        kind: "para",
        topY: curGroup[0].topY,
        bottomY: curGroup[curGroup.length - 1].bottomY,
        lines: curGroup,
      });
    }

    // Order all blocks cleanly from top to bottom of the page.
    blocks.sort((a, b) => b.topY - a.topY);

    // Unused horizontal rules that may serve as heading underlines.
    const usedRuleYs = new Set<number>();
    for (const blk of blocks) {
      if (blk.kind === "table" || blk.kind === "box") {
        for (const r of rules) {
          if (r.dir === "H" && r.y1 >= blk.bottomY - 4 && r.y1 <= blk.topY + 4) {
            usedRuleYs.add(r.y1);
          }
        }
      }
    }
    const underlineRules = rules.filter(
      (r) => r.dir === "H" && !usedRuleYs.has(r.y1) && r.x2 - r.x1 >= contentWidth * 0.35,
    );

    // Minimum body X on this page for clean relative left indentation.
    const leftAlignedXs = remaining
      .filter((l) => detectAlignment(l.x, l.rightX, contentLeft, contentRight) === AlignmentType.LEFT)
      .map((l) => l.x);
    const pageBaseLeft = leftAlignedXs.length > 0 ? Math.min(...leftAlignedXs) : contentLeft;

    // Pre-calculate per-block baseline spacing and check total estimated vertical height
    // against the page's printable height so Word's font metrics never spill 2-3 lines onto
    // an extra overflow page before the next page's pageBreakBefore.
    const usablePageH = pageMetrics.heightPt - pageMetrics.topPt - pageMetrics.bottomPt;
    const rawBeforePts: number[] = [];
    let estContentH = 0;
    let scanPrevY: number | null = null;
    let scanPrevFs = bodyFontSize;

    for (let bi = 0; bi < blocks.length; bi++) {
      const blk = blocks[bi];
      let beforePt = 0;
      if (blk.kind === "table") {
        if (scanPrevY !== null) {
          beforePt = Math.max(0, Math.min(scanPrevY - blk.topY - scanPrevFs * 0.4, 22));
        }
        const tblH = Math.max(blk.topY - blk.bottomY, blk.rowBands.length * (bodyFontSize * 1.45 + 6));
        estContentH += tblH;
        scanPrevY = blk.bottomY;
        scanPrevFs = bodyFontSize;
      } else if (blk.kind === "box") {
        if (scanPrevY !== null) {
          beforePt = Math.max(0, Math.min(scanPrevY - blk.topY - scanPrevFs * 0.4, 22));
        }
        estContentH += Math.max(blk.topY - blk.bottomY, blk.lines.length * bodyFontSize * 1.3 + 10);
        scanPrevY = blk.bottomY;
        scanPrevFs = blk.lines[blk.lines.length - 1]?.fontSize || bodyFontSize;
      } else {
        const firstLine = blk.lines[0];
        const lastLine = blk.lines[blk.lines.length - 1];
        if (scanPrevY !== null) {
          // Baseline-to-baseline delta minus Word's natural single-spaced line height (~1.26x em).
          const dy = scanPrevY - firstLine.y;
          const inherentH = Math.max(scanPrevFs * 1.24, scanPrevFs * 0.36 + firstLine.fontSize * 0.92);
          beforePt = Math.max(0, Math.min(dy - inherentH, 24));
        }
        estContentH += blk.lines.reduce((s, l) => s + l.fontSize * 1.24, 0);
        scanPrevY = lastLine.y;
        scanPrevFs = lastLine.fontSize;
      }
      rawBeforePts.push(beforePt);
    }

    const totalBeforePt = rawBeforePts.reduce((a, b) => a + b, 0);
    const totalEstH = estContentH + totalBeforePt;
    const budgetH = usablePageH * 0.93;
    const spaceScale =
      totalEstH > budgetH && totalBeforePt > 4
        ? Math.max(0.25, (budgetH - estContentH) / totalBeforePt)
        : 0.92;

    let isFirstOnPage = true;

    for (let bi = 0; bi < blocks.length; bi++) {
      const blk = blocks[bi];
      const needsPageBreak = pIdx > 0 && isFirstOnPage;
      const scaledBeforePt = needsPageBreak ? 0 : rawBeforePts[bi] * spaceScale;

      if (blk.kind === "table") {
        if (scaledBeforePt > 6 && docChildren.length > 0) {
          docChildren.push(
            new Paragraph({
              spacing: { before: 0, after: Math.min(ptToTwip(scaledBeforePt * 0.5), 140), line: 100 },
              children: [new TextRun({ text: "", size: 4 })],
            }),
          );
        }
        docChildren.push(buildTableElement(blk, rects, rules, needsPageBreak));
        totalTables++;
        isFirstOnPage = false;
        continue;
      }

      if (blk.kind === "box") {
        docChildren.push(buildBoxElement(blk, rules, bodyFontSize, needsPageBreak));
        totalTables++;
        isFirstOnPage = false;
        continue;
      }

      // Normal paragraph block
      const firstLine = blk.lines[0];
      const lastLine = blk.lines[blk.lines.length - 1];
      const isMono = firstLine.isMono;

      const align = isMono
        ? AlignmentType.LEFT
        : detectAlignment(
            Math.min(...blk.lines.map((l) => l.x)),
            Math.max(...blk.lines.map((l) => l.rightX)),
            contentLeft,
            contentRight,
          );

      const indentPt = align === AlignmentType.LEFT ? Math.max(0, firstLine.x - pageBaseLeft) : 0;

      // Merge run specs across wrapped lines in this paragraph.
      const mergedSpecs: StyledRunSpec[] = [];
      blk.lines.forEach((ln, idx) => {
        const specs = itemsToRunSpecs(ln.items, isMono);
        if (idx > 0 && specs.length > 0 && mergedSpecs.length > 0) {
          const last = mergedSpecs[mergedSpecs.length - 1];
          if (!/\s$/.test(last.text) && !/^\s/.test(specs[0].text)) {
            last.text += " ";
          }
        }
        mergedSpecs.push(...specs);
      });

      const spaceBeforeTwip = isMono
        ? scaledBeforePt > 2
          ? ptToTwip(Math.min(scaledBeforePt * 0.7, 10))
          : 0
        : scaledBeforePt > 0.8
          ? ptToTwip(scaledBeforePt)
          : 0;

      // Check if an underline rule sits directly below this paragraph.
      const underline = underlineRules.find(
        (r) => r.y1 <= lastLine.y && lastLine.y - r.y1 <= 11 && r.y1 >= lastLine.bottomY - 8,
      );

      const monoPad = isMono && indentPt > 2 ? " ".repeat(Math.min(Math.round(indentPt / (firstLine.fontSize * 0.55)), 24)) : "";

      docChildren.push(
        new Paragraph({
          pageBreakBefore: needsPageBreak ? true : undefined,
          alignment: align,
          indent: !isMono && indentPt >= 3.5 ? { left: Math.min(ptToTwip(indentPt), 4320) } : undefined,
          spacing: {
            before: spaceBeforeTwip,
            after: 0,
            line: isMono ? 232 : 240,
          },
          border: underline
            ? {
                bottom: {
                  style: BorderStyle.SINGLE,
                  color: underline.color,
                  size: Math.max(4, Math.min(24, Math.round(underline.thickness * 8))),
                  space: 3,
                },
              }
            : undefined,
          children: specsToTextRuns(mergedSpecs, monoPad),
        }),
      );

      isFirstOnPage = false;
    }
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: defaultFont,
            size: Math.round(bodyFontSize * 2),
            color: "000000",
          },
          paragraph: {
            spacing: { before: 0, after: 0, line: 240 },
          },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: ptToTwip(pageMetrics.widthPt),
              height: ptToTwip(pageMetrics.heightPt),
            },
            margin: {
              top: ptToTwip(pageMetrics.topPt),
              bottom: ptToTwip(pageMetrics.bottomPt),
              left: ptToTwip(pageMetrics.leftPt),
              right: ptToTwip(pageMetrics.rightPt),
            },
          },
        },
        children: docChildren,
      },
    ],
  });

  const blob = await Packer.toBlob(doc);
  return {
    blob,
    pages: richPages.length,
    lines: totalLines,
    tables: totalTables,
  };
}
