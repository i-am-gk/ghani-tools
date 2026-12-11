/**
 * Post-processing for the docx-preview render used by Word to PDF.
 *
 * docx-preview renders a .docx faithfully in most respects, but three of
 * its behaviours break the "exactly the same as Word" promise for this
 * tool, all confirmed against the test file
 * Simple_Notes_Persistence_Commented_Solution-v2.docx:
 *
 * 1. PARAGRAPH BOTTOM BORDERS become a strikethrough in the Download PDF.
 *    Word stores a heading underline as a paragraph bottom border
 *    (<w:pBdr><w:bottom .../></w:pBdr>). docx-preview renders it correctly
 *    as an inline `border-bottom` on the <p>, and the on-screen preview
 *    shows it correctly UNDER the heading. But html2canvas (used for
 *    "Download PDF") draws that border at the wrong height — straight
 *    through the middle of the text. Fix: replace every <p> bottom/top
 *    border with a real divider <div> of the same colour and thickness,
 *    placed where the border was. A plain block is drawn correctly by
 *    html2canvas AND by the browser's print path.
 *
 * 2. BODY TEXT renders in a SERIF font (Cambria), not the document's font.
 *    Runs with no explicit font in the .docx rely on the Normal paragraph
 *    style (Calibri in the test file). docx-preview does not apply the
 *    Normal style's font to those runs; its stylesheet instead gives every
 *    span `font-family: var(--docx-minorHAnsi-font)`, and the theme's
 *    minor font is Cambria — a serif font. Fix: read the Normal style's
 *    font from word/styles.xml (and the theme's major/minor fonts from
 *    word/theme/theme1.xml) and set a proper font stack, with generic
 *    fallbacks, on every span. Spans with an explicit font keep theirs
 *    (only the missing fallbacks are added).
 *
 * 3. ASCII-ART / UML diagrams MISALIGN.
 *    The UML diagram is one Consolas span whose columns are built out of
 *    runs of spaces. docx-preview gives spans `white-space: pre-wrap;
 *    overflow-wrap: break-word`, so when the fallback monospace font is
 *    wider than Consolas (Consolas is missing on machines without Word),
 *    long diagram lines wrap mid-diagram and the columns break. Fix:
 *    monospace spans get `white-space: pre` + `overflow-wrap: normal`
 *    (never wrap) and their spaces are converted to non-breaking spaces,
 *    which no renderer collapses and which are exactly one character wide
 *    in any monospace font. (Minor trade-off: copied text from the Print
 *    PDF will contain non-breaking spaces inside code/UML blocks.)
 *
 * Everything here is client-side and free. If any step of the fix fails,
 * convert() keeps the un-fixed render rather than failing the conversion.
 */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** Font name (lowercase) -> full stack with a proper generic fallback. */
const FONT_STACKS: Record<string, string> = {
  calibri: "Calibri, Carlito, Arial, Helvetica, sans-serif",
  arial: "Arial, Helvetica, sans-serif",
  helvetica: "Helvetica, Arial, sans-serif",
  verdana: "Verdana, Geneva, sans-serif",
  tahoma: "Tahoma, Geneva, sans-serif",
  "segoe ui": "'Segoe UI', Tahoma, Geneva, sans-serif",
  "trebuchet ms": "'Trebuchet MS', Verdana, sans-serif",
  cambria: "Cambria, Georgia, 'Times New Roman', serif",
  georgia: "Georgia, 'Times New Roman', serif",
  "times new roman": "'Times New Roman', Times, serif",
  garamond: "Garamond, Georgia, serif",
  consolas: "Consolas, 'Courier New', Courier, monospace",
  "courier new": "'Courier New', Courier, monospace",
  courier: "Courier, 'Courier New', monospace",
  "lucida console": "'Lucida Console', 'Courier New', monospace",
};

function fontStack(name: string | null | undefined): string {
  if (!name) return FONT_STACKS.calibri;
  const key = name.trim().toLowerCase();
  if (FONT_STACKS[key]) return FONT_STACKS[key];
  const first = /\s/.test(name) ? `'${name.trim()}'` : name.trim();
  if (/mono|courier|consolas|code/i.test(name)) {
    return `${first}, 'Courier New', Courier, monospace`;
  }
  // Unknown font: keep the name, fall back to a sans face rather than the
  // browser's unpredictable default (which is what produced serif body
  // text for a Calibri document).
  return `${first}, sans-serif`;
}

function firstFontName(family: string): string {
  return family
    .split(",")[0]
    .trim()
    .replace(/^['"]|['"]$/g, "");
}

function attr(el: Element | null, name: string): string | null {
  return el ? el.getAttribute(name) : null;
}

/**
 * Read the document's fonts from the .docx itself:
 * - normal: the Normal paragraph style's font (what Word uses for runs
 *   with no explicit font), falling back to the theme's minor font.
 * - major / minor: the theme's major/minor latin fonts (used by runs
 *   that explicitly reference the theme fonts).
 */
async function readDocxFonts(
  arrayBuffer: ArrayBuffer,
): Promise<{ normal: string; major: string; minor: string }> {
  const fallback = { normal: "Calibri", major: "Calibri", minor: "Cambria" };
  try {
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(arrayBuffer);
    const parser = new DOMParser();

    let themeMajor: string | null = null;
    let themeMinor: string | null = null;
    const themeFile = zip.file("word/theme/theme1.xml");
    if (themeFile) {
      const themeDoc = parser.parseFromString(
        await themeFile.async("string"),
        "text/xml",
      );
      const majorFont = themeDoc.getElementsByTagNameNS(A_NS, "majorFont")[0];
      const minorFont = themeDoc.getElementsByTagNameNS(A_NS, "minorFont")[0];
      themeMajor = attr(
        majorFont?.getElementsByTagNameNS(A_NS, "latin")[0] ?? null,
        "typeface",
      );
      themeMinor = attr(
        minorFont?.getElementsByTagNameNS(A_NS, "latin")[0] ?? null,
        "typeface",
      );
    }

    let normalFont: string | null = null;
    const stylesFile = zip.file("word/styles.xml");
    if (stylesFile) {
      const stylesDoc = parser.parseFromString(
        await stylesFile.async("string"),
        "text/xml",
      );
      const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
      for (let i = 0; i < styles.length; i++) {
        const style = styles[i];
        if (attr(style, "w:styleId") !== "Normal") continue;
        const rPr = style.getElementsByTagNameNS(W_NS, "rPr")[0];
        const rFonts = rPr?.getElementsByTagNameNS(W_NS, "rFonts")[0];
        normalFont =
          attr(rFonts ?? null, "w:ascii") || attr(rFonts ?? null, "w:hAnsi");
        break;
      }
    }

    return {
      normal: normalFont || themeMinor || fallback.normal,
      major: themeMajor || fallback.major,
      minor: themeMinor || fallback.minor,
    };
  } catch (e) {
    console.warn("GK: could not read fonts from the .docx, using defaults.", e);
    return fallback;
  }
}

/** Fix 2: give every span the document's real font (with fallbacks). */
function fixFonts(container: HTMLElement, fonts: { normal: string; major: string; minor: string }) {
  const normalStack = fontStack(fonts.normal);
  const majorStack = fontStack(fonts.major);
  const minorStack = fontStack(fonts.minor);
  container.querySelectorAll("span").forEach((span) => {
    const el = span as HTMLElement;
    const ff = el.style.fontFamily || "";
    if (!ff) {
      // No explicit font: in Word this run uses the Normal style's font.
      el.style.fontFamily = normalStack;
      return;
    }
    if (ff.includes("--docx-majorHAnsi-font")) {
      el.style.fontFamily = majorStack;
      return;
    }
    if (ff.includes("--docx-minorHAnsi-font")) {
      el.style.fontFamily = minorStack;
      return;
    }
    // Explicit font name: keep it, but add the missing generic fallback
    // so a machine without that font degrades to the right kind of face
    // (e.g. Calibri -> sans, not the browser's serif default).
    const first = firstFontName(ff);
    const stack = FONT_STACKS[first.toLowerCase()];
    if (stack) el.style.fontFamily = stack;
  });
}

/**
 * Fix 1: turn a paragraph's top/bottom border into a real divider div.
 * `side` is "Bottom" or "Top". The divider takes over the paragraph's
 * margin on that side, so the line sits exactly where the border was:
 * directly under (or over) the text, with the same gap to the next
 * paragraph as the preview showed.
 */
function borderToDivider(p: HTMLElement, side: "Bottom" | "Top") {
  const width = (p.style as CSSStyleDeclaration)[
    `border${side}Width` as const
  ] as string;
  const style = (p.style as CSSStyleDeclaration)[
    `border${side}Style` as const
  ] as string;
  const color = (p.style as CSSStyleDeclaration)[
    `border${side}Color` as const
  ] as string;
  if (
    !width ||
    !style ||
    style === "none" ||
    style === "hidden" ||
    parseFloat(width) <= 0
  ) {
    return;
  }

  const div = document.createElement("div");
  div.className = "gk-docx-divider";
  div.setAttribute("aria-hidden", "true");
  div.style.display = "block";
  div.style.width = "100%";
  div.style.height = width;
  div.style.backgroundColor = color || "currentColor";
  div.style.padding = "0";
  div.style.border = "0";

  if (side === "Bottom") {
    div.style.marginTop = "0";
    div.style.marginBottom = p.style.marginBottom || "0";
    div.style.breakBefore = "avoid";
    div.style.pageBreakBefore = "avoid";
    p.style.borderBottom = "";
    p.style.marginBottom = "0";
    p.style.breakAfter = "avoid";
    p.style.pageBreakAfter = "avoid";
    p.after(div);
  } else {
    div.style.marginBottom = "0";
    div.style.marginTop = p.style.marginTop || "0";
    div.style.breakAfter = "avoid";
    div.style.pageBreakAfter = "avoid";
    p.style.borderTop = "";
    p.style.marginTop = "0";
    p.style.breakBefore = "avoid";
    p.style.pageBreakBefore = "avoid";
    p.before(div);
  }
}

function fixParagraphBorders(container: HTMLElement) {
  // Only <p> elements: table-cell borders (td/th) are drawn correctly by
  // html2canvas and must be left alone.
  container.querySelectorAll("p").forEach((p) => {
    const el = p as HTMLElement;
    borderToDivider(el, "Bottom");
    borderToDivider(el, "Top");
  });
}

const MONO_FIRST = new Set([
  "consolas",
  "courier new",
  "courier",
  "monospace",
  "lucida console",
]);

/** Fix 3: monospace (code / ASCII-art) spans must never wrap or collapse. */
function fixMonospace(container: HTMLElement) {
  container.querySelectorAll("span").forEach((span) => {
    const el = span as HTMLElement;
    const first = firstFontName(el.style.fontFamily || "").toLowerCase();
    if (!MONO_FIRST.has(first) && !/mono/i.test(el.style.fontFamily || "")) {
      return;
    }
    el.style.whiteSpace = "pre";
    el.style.overflowWrap = "normal";
    el.style.wordBreak = "normal";
    // Non-breaking spaces: no renderer collapses them, and in a monospace
    // font a non-breaking space is exactly one character wide, so the
    // columns of an ASCII diagram stay lined up.
    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const textNodes: Text[] = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode as Text);
    textNodes.forEach((node) => {
      node.data = node.data.replace(/ /g, "\u00A0");
    });
  });
}

/**
 * Run all three fixes on a container that docx-preview has just rendered.
 * Call once, right after renderAsync, before the preview is shown, the
 * Download PDF is made, or window.print() runs — all three use the same
 * fixed DOM.
 */
export async function fixRenderedDocx(
  container: HTMLElement,
  arrayBuffer: ArrayBuffer,
): Promise<void> {
  const fonts = await readDocxFonts(arrayBuffer);
  fixFonts(container, fonts);
  fixParagraphBorders(container);
  fixMonospace(container);
}
