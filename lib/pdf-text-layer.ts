import type { jsPDF } from "jspdf";

const WINANSI_SPECIAL = new Set([
  0x20ac, 0x201a, 0x0192, 0x201e, 0x2026, 0x2020, 0x2021, 0x02c6, 0x2030,
  0x0160, 0x2039, 0x0152, 0x017d, 0x2018, 0x2019, 0x201c, 0x201d, 0x2022,
  0x2013, 0x2014, 0x02dc, 0x2122, 0x0161, 0x203a, 0x0153, 0x017e, 0x0178,
]);

const CHAR_REPLACEMENTS: Record<string, string> = {
  "\u00a0": " ",
  "\u2002": " ",
  "\u2003": " ",
  "\u2009": " ",
  "\u2010": "-",
  "\u2011": "-",
  "\u2012": "-",
  "\u2212": "-",
  "\u2192": "->",
  "\u2190": "<-",
  "\u2194": "<->",
  "\u21d2": "=>",
  "\u2264": "<=",
  "\u2265": ">=",
  "\u2260": "!=",
  "\u2248": "~=",
  "\u2713": "[x]",
  "\u2714": "[x]",
  "\u2717": "[ ]",
  "\u2718": "[ ]",
};

/**
 * Normalize text for jsPDF's standard WinAnsi fonts.
 * Any character outside WinAnsi must be removed/mapped so jsPDF never
 * switches into broken 16-bit fallback mode for the whole run.
 */
function toWinAnsiSafe(raw: string): string {
  let out = "";
  for (const ch of raw) {
    if (CHAR_REPLACEMENTS[ch] !== undefined) {
      out += CHAR_REPLACEMENTS[ch];
      continue;
    }
    const code = ch.charCodeAt(0);
    if (
      (code >= 0x20 && code <= 0x7e) ||
      (code >= 0xa0 && code <= 0xff) ||
      WINANSI_SPECIAL.has(code)
    ) {
      out += ch;
    }
  }
  return out;
}

type LineFragment = {
  text: string;
  left: number;
  top: number;
  right: number;
  bottom: number;
};

function isElementVisible(el: HTMLElement): boolean {
  let cur: HTMLElement | null = el;
  while (cur) {
    const cs = window.getComputedStyle(cur);
    if (cs.display === "none" || cs.visibility === "hidden" || cs.opacity === "0") {
      return false;
    }
    if (cur.tagName === "SECTION") break;
    cur = cur.parentElement;
  }
  return true;
}

function splitTextNodeByLines(node: Text, fontPx: number): LineFragment[] {
  const data = node.data;
  if (!data || !data.replace(/[\s\u00a0]/g, "")) return [];

  const range = document.createRange();
  range.selectNodeContents(node);
  const rects = Array.from(range.getClientRects()).filter(
    (r) => r.width > 0.4 && r.height > 0.4,
  );
  if (rects.length === 0) return [];

  if (rects.length === 1) {
    return [
      {
        text: data,
        left: rects[0].left,
        top: rects[0].top,
        right: rects[0].right,
        bottom: rects[0].bottom,
      },
    ];
  }

  // Wrapped text node: group word/whitespace tokens by visual line top.
  const fragments: LineFragment[] = [];
  const tokenRegex = /\S+\s*|\s+/g;
  let match: RegExpExecArray | null;
  let current: LineFragment | null = null;
  const lineTol = Math.max(3, fontPx * 0.45);

  while ((match = tokenRegex.exec(data)) !== null) {
    const start = match.index;
    const end = start + match[0].length;
    range.setStart(node, start);
    range.setEnd(node, end);
    const tokenRects = Array.from(range.getClientRects()).filter(
      (r) => r.width > 0.2 && r.height > 0.2,
    );
    if (tokenRects.length === 0) {
      if (current) current.text += match[0];
      continue;
    }
    const r = tokenRects[0];
    if (current && Math.abs(r.top - current.top) <= lineTol) {
      current.text += match[0];
      current.left = Math.min(current.left, r.left);
      current.right = Math.max(current.right, r.right);
      current.top = Math.min(current.top, r.top);
      current.bottom = Math.max(current.bottom, r.bottom);
    } else {
      if (current) fragments.push(current);
      current = {
        text: match[0],
        left: r.left,
        top: r.top,
        right: r.right,
        bottom: r.bottom,
      };
    }
  }
  if (current) fragments.push(current);
  return fragments;
}

/**
 * Add an invisible selectable/searchable text layer and clickable links
 * matching the live DOM positions inside a single paginated <section>.
 */
export function addInvisibleTextLayer(
  pdf: jsPDF,
  section: HTMLElement,
  pageWidthPt: number,
  pageHeightPt: number,
) {
  const secRect = section.getBoundingClientRect();
  if (secRect.width <= 0 || secRect.height <= 0) return;

  const pxToPtX = pageWidthPt / secRect.width;
  const pxToPtY = pageHeightPt / secRect.height;

  const walker = document.createTreeWalker(section, NodeFilter.SHOW_TEXT);
  let node: Node | null;
  while ((node = walker.nextNode())) {
    const textNode = node as Text;
    const parent = textNode.parentElement;
    if (!parent) continue;
    if (parent.tagName === "STYLE" || parent.tagName === "SCRIPT") continue;
    if (!isElementVisible(parent)) continue;

    const cs = window.getComputedStyle(parent);
    const fontPx = parseFloat(cs.fontSize) || 14;
    const fontPt = Math.max(4, Math.min(fontPx * pxToPtY, 96));
    const bold = cs.fontWeight === "bold" || parseInt(cs.fontWeight, 10) >= 600;
    const italic = cs.fontStyle === "italic" || cs.fontStyle === "oblique";
    const isMono = /mono|consolas|courier/i.test(cs.fontFamily || "");

    const fontName = isMono ? "courier" : "helvetica";
    const fontStyle =
      bold && italic ? "bolditalic" : bold ? "bold" : italic ? "italic" : "normal";

    const fragments = splitTextNodeByLines(textNode, fontPx);
    for (const frag of fragments) {
      const safe = toWinAnsiSafe(frag.text);
      if (!safe.trim()) continue;

      const xPt = (frag.left - secRect.left) * pxToPtX;
      const bottomPt = (frag.bottom - secRect.top) * pxToPtY;
      const boxWidthPt = (frag.right - frag.left) * pxToPtX;

      if (xPt < -5 || xPt > pageWidthPt + 5 || bottomPt < 0 || bottomPt > pageHeightPt + 5) {
        continue;
      }

      pdf.setFont(fontName, fontStyle);
      pdf.setFontSize(fontPt);
      const measuredW = pdf.getTextWidth(safe);
      const hScale =
        measuredW > 0 && boxWidthPt > 1
          ? Math.max(0.55, Math.min(1.45, boxWidthPt / measuredW))
          : 1;

      pdf.text(safe, xPt, bottomPt, {
        renderingMode: "invisible",
        baseline: "bottom",
        horizontalScale: hScale,
      });
    }
  }

  // Add clickable link annotations for external URLs and mailto links.
  section.querySelectorAll("a[href]").forEach((anchor) => {
    const a = anchor as HTMLAnchorElement;
    const href = a.getAttribute("href") || "";
    if (!/^https?:|^mailto:/i.test(href)) return;
    if (!isElementVisible(a)) return;
    const range = document.createRange();
    range.selectNodeContents(a);
    Array.from(range.getClientRects()).forEach((r) => {
      if (r.width <= 1 || r.height <= 1) return;
      pdf.link(
        (r.left - secRect.left) * pxToPtX,
        (r.top - secRect.top) * pxToPtY,
        r.width * pxToPtX,
        r.height * pxToPtY,
        { url: href },
      );
    });
  });
}
