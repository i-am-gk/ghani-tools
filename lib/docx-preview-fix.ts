/**
 * Post-processing for the docx-preview render used by Word to PDF.
 *
 * Repairs known docx-preview fidelity gaps after renderAsync:
 *  1. Font resolution: reads docDefaults, Normal style, and theme fonts
 *     from the .docx XML so body runs get Normal's font (e.g. Calibri)
 *     instead of Cambria, without clobbering styled paragraphs/code/tables,
 *     and ensures missing fonts degrade to the right family stack.
 *  2. Hyphenation & spacing bugs: disables docx-preview's global
 *     `hyphens: auto` (which breaks words like "initialize" mid-word in
 *     html2canvas) and fixes `lineRule="atLeast"` (`calc(100% + Xpt)`).
 *  3. Paragraph borders: turns <p> top/bottom borders (heading underlines)
 *     into real divider <div>s so html2canvas never draws them through text.
 *  4. Monospace / code / UML alignment: detects monospace runs via computed
 *     style, preserves spaces with non-breaking spaces + `white-space: pre`,
 *     prevents inter-span wrapping on code lines, and gently fits slightly
 *     wide code/UML blocks when fallback monospace fonts are wider than
 *     Consolas.
 *  5. Keep-with-next metadata: tags headings, dividers, and <w:keepNext>
 *     paragraphs for the DOM paginator.
 */

const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";

/** Font name (lowercase) -> full stack with a proper generic fallback. */
const FONT_STACKS: Record<string, string> = {
  calibri: "Calibri, Carlito, Arial, Helvetica, sans-serif",
  "calibri light": "'Calibri Light', Calibri, Carlito, Arial, Helvetica, sans-serif",
  arial: "Arial, Helvetica, sans-serif",
  helvetica: "Helvetica, Arial, sans-serif",
  verdana: "Verdana, Geneva, sans-serif",
  tahoma: "Tahoma, Geneva, sans-serif",
  "segoe ui": "'Segoe UI', Tahoma, Geneva, sans-serif",
  "trebuchet ms": "'Trebuchet MS', Verdana, sans-serif",
  cambria: "Cambria, Caladea, Georgia, 'Times New Roman', serif",
  georgia: "Georgia, 'Times New Roman', serif",
  "times new roman": "'Times New Roman', Times, serif",
  garamond: "Garamond, Georgia, serif",
  consolas: "Consolas, 'Courier New', Courier, monospace",
  "courier new": "'Courier New', Courier, monospace",
  courier: "Courier, 'Courier New', monospace",
  "lucida console": "'Lucida Console', 'Courier New', monospace",
};

const MONO_FIRST = new Set([
  "consolas",
  "courier new",
  "courier",
  "monospace",
  "lucida console",
  "dejavu sans mono",
  "liberation mono",
  "inconsolata",
  "jetbrains mono",
  "fira code",
  "fira mono",
  "menlo",
  "monaco",
]);

function fontStack(name: string | null | undefined): string {
  if (!name) return FONT_STACKS.calibri;
  const clean = name.trim().replace(/^['"]|['"]$/g, "");
  const key = clean.toLowerCase();
  if (FONT_STACKS[key]) return FONT_STACKS[key];
  const first = /\s/.test(clean) ? `'${clean}'` : clean;
  if (/mono|courier|consolas|code/i.test(clean)) {
    return `${first}, 'Courier New', Courier, monospace`;
  }
  if (/serif|roman|georgia|cambria|garamond|palatino/i.test(clean) && !/sans/i.test(clean)) {
    return `${first}, Georgia, 'Times New Roman', serif`;
  }
  return `${first}, Arial, Helvetica, sans-serif`;
}

function firstFontName(family: string): string {
  return family
    .split(",")[0]
    .trim()
    .replace(/^['"]|['"]$/g, "");
}

function isMonospaceFont(family: string): boolean {
  const first = firstFontName(family).toLowerCase();
  return MONO_FIRST.has(first) || /mono|consolas|courier/i.test(family);
}

function attr(el: Element | null, name: string): string | null {
  if (!el) return null;
  const direct = el.getAttribute(name);
  if (direct !== null) return direct;
  const local = name.includes(":") ? name.split(":")[1] : name;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    if (a.localName === local) return a.value;
  }
  return null;
}

type BoxPad = { top?: number; right?: number; bottom?: number; left?: number };

type FieldRunInfo = {
  visIdx: number;
  kind: "PAGE" | "NUMPAGES";
  cachedText: string;
};

type PartFieldPara = {
  normText: string;
  fields: FieldRunInfo[];
};

type SectHeaderFooterMeta = {
  titlePg: boolean;
  hasFirstHeader: boolean;
  hasFirstFooter: boolean;
  hasDefaultHeader: boolean;
  hasDefaultFooter: boolean;
  defaultHeaderFields: PartFieldPara[];
  defaultFooterFields: PartFieldPara[];
};

type DocxMeta = {
  normal: string;
  docDefaultFont: string | null;
  major: string;
  minor: string;
  keepNextStyleIds: Set<string>;
  keepNextTexts: Set<string>;
  keepNextMediaIndices: Set<number>;
  boxBdrPaddingByText: Map<string, BoxPad>;
  exactLineStyleIds: Set<string>;
  hasAnyExactLineRule: boolean;
  tblHeaderRowsByTable: Set<number>[];
  sectionsMeta: SectHeaderFooterMeta[];
  allHeaderFooterFields: PartFieldPara[];
};

function resolveThemeAlias(
  themeAlias: string | null,
  major: string,
  minor: string,
): string | null {
  if (!themeAlias) return null;
  if (/^major/i.test(themeAlias)) return major;
  if (/^minor/i.test(themeAlias)) return minor;
  return null;
}

function readRFontsFromRPr(
  rPr: Element | undefined | null,
  major: string,
  minor: string,
): string | null {
  if (!rPr) return null;
  const rFonts = rPr.getElementsByTagNameNS(W_NS, "rFonts")[0];
  if (!rFonts) return null;
  const explicit =
    attr(rFonts, "w:ascii") ||
    attr(rFonts, "w:hAnsi") ||
    attr(rFonts, "w:cs");
  if (explicit) return explicit;
  const themeRef =
    attr(rFonts, "w:asciiTheme") ||
    attr(rFonts, "w:hAnsiTheme") ||
    attr(rFonts, "w:cstheme");
  return resolveThemeAlias(themeRef, major, minor);
}

export async function hasLastRenderedPageBreaks(arrayBuffer: ArrayBuffer): Promise<boolean> {
  try {
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(arrayBuffer);
    const docFile = zip.file("word/document.xml");
    if (!docFile) return false;
    const xml = await docFile.async("string");
    return xml.includes("lastRenderedPageBreak");
  } catch {
    return false;
  }
}

/**
 * Strip redundant <w:lastRenderedPageBreak/> elements before docx-preview parses
 * the document. When Word saves a file with <w:pageBreakBefore/> (direct or via
 * paragraph style) or an explicit <w:br w:type="page"/>, Word ALSO writes a
 * <w:lastRenderedPageBreak/> at the start of the new page's first paragraph.
 * docx-preview splits on BOTH, creating a phantom blank page (and stranding any
 * paragraph border on that blank page).
 */
export async function preprocessDocxBuffer(arrayBuffer: ArrayBuffer): Promise<ArrayBuffer> {
  try {
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(arrayBuffer);
    const docFile = zip.file("word/document.xml");
    if (!docFile) return arrayBuffer;

    const docXmlStr = await docFile.async("string");
    if (!docXmlStr.includes("lastRenderedPageBreak")) return arrayBuffer;

    const parser = new DOMParser();

    // Collect styleIds that enable pageBreakBefore (including via basedOn inheritance).
    const pageBreakStyleIds = new Set<string>();
    const stylesFile = zip.file("word/styles.xml");
    if (stylesFile) {
      const stylesDoc = parser.parseFromString(await stylesFile.async("string"), "text/xml");
      const basedOnMap = new Map<string, string>();
      const directPb = new Set<string>();
      const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
      for (let i = 0; i < styles.length; i++) {
        const s = styles[i];
        const id = attr(s, "w:styleId");
        if (!id) continue;
        const basedOn = s.getElementsByTagNameNS(W_NS, "basedOn")[0];
        const bVal = attr(basedOn ?? null, "w:val");
        if (bVal) basedOnMap.set(id, bVal);
        const pPr = s.getElementsByTagNameNS(W_NS, "pPr")[0];
        const pbb = pPr?.getElementsByTagNameNS(W_NS, "pageBreakBefore")[0];
        if (isEnabledFlag(pbb)) directPb.add(id);
      }
      const hasInheritedPb = (id: string, seen = new Set<string>()): boolean => {
        if (directPb.has(id)) return true;
        if (seen.has(id)) return false;
        seen.add(id);
        const parent = basedOnMap.get(id);
        return parent ? hasInheritedPb(parent, seen) : false;
      };
      for (let i = 0; i < styles.length; i++) {
        const id = attr(styles[i], "w:styleId");
        if (id && hasInheritedPb(id)) pageBreakStyleIds.add(id);
      }
    }

    const docXml = parser.parseFromString(docXmlStr, "text/xml");
    const body = docXml.getElementsByTagNameNS(W_NS, "body")[0];
    if (!body) return arrayBuffer;

    const stripLeadingLastRenderedBreaks = (p: Element): number => {
      let removed = 0;
      const toRemove: Element[] = [];
      let hitVisible = false;

      const walk = (node: Element) => {
        for (let c = 0; c < node.childNodes.length && !hitVisible; c++) {
          const child = node.childNodes[c];
          if (child.nodeType !== Node.ELEMENT_NODE) continue;
          const el = child as Element;
          const ln = el.localName;
          if (ln === "pPr" || ln === "rPr" || ln === "bookmarkStart" || ln === "bookmarkEnd" || ln === "proofErr") {
            continue;
          }
          if (ln === "lastRenderedPageBreak") {
            toRemove.push(el);
            continue;
          }
          if (ln === "t") {
            if ((el.textContent || "").length > 0) hitVisible = true;
            continue;
          }
          if (ln === "drawing" || ln === "pict" || ln === "object" || ln === "tab" || ln === "sym") {
            hitVisible = true;
            continue;
          }
          if (ln === "br") {
            hitVisible = true;
            continue;
          }
          walk(el);
        }
      };

      walk(p);
      for (const el of toRemove) {
        el.parentNode?.removeChild(el);
        removed++;
      }
      return removed;
    };

    const paraHasExplicitPageBreakAfter = (p: Element): boolean => {
      const brs = p.getElementsByTagNameNS(W_NS, "br");
      for (let i = 0; i < brs.length; i++) {
        if (attr(brs[i], "w:type") === "page") return true;
      }
      const pPr = Array.from(p.childNodes).find(
        (n) => n.nodeType === Node.ELEMENT_NODE && (n as Element).localName === "pPr",
      ) as Element | undefined;
      if (pPr && pPr.getElementsByTagNameNS(W_NS, "sectPr").length > 0) return true;
      return false;
    };

    let totalRemoved = 0;
    let prevEndedWithExplicitBreak = true; // Leading break on first paragraph of body is always redundant.

    for (let i = 0; i < body.childNodes.length; i++) {
      const child = body.childNodes[i];
      if (child.nodeType !== Node.ELEMENT_NODE) continue;
      const el = child as Element;
      if (el.localName === "p") {
        const pPr = Array.from(el.childNodes).find(
          (n) => n.nodeType === Node.ELEMENT_NODE && (n as Element).localName === "pPr",
        ) as Element | undefined;
        const directPbb = pPr?.getElementsByTagNameNS(W_NS, "pageBreakBefore")[0];
        const pStyleEl = pPr?.getElementsByTagNameNS(W_NS, "pStyle")[0];
        const styleId = attr(pStyleEl ?? null, "w:val");
        const hasPbb =
          isEnabledFlag(directPbb) ||
          (Boolean(styleId) && !directPbb && pageBreakStyleIds.has(styleId!));

        if (hasPbb || prevEndedWithExplicitBreak) {
          totalRemoved += stripLeadingLastRenderedBreaks(el);
        }

        const hasTextOrMedia =
          readXmlParaText(el).length > 0 ||
          el.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
          el.getElementsByTagNameNS(W_NS, "pict").length > 0;
        if (paraHasExplicitPageBreakAfter(el)) {
          prevEndedWithExplicitBreak = true;
        } else if (hasTextOrMedia) {
          prevEndedWithExplicitBreak = false;
        }
      } else if (el.localName === "tbl") {
        prevEndedWithExplicitBreak = false;
      }
    }

    if (totalRemoved === 0) return arrayBuffer;

    const serialized = new XMLSerializer().serializeToString(docXml);
    zip.file("word/document.xml", serialized);
    return await zip.generateAsync({ type: "arraybuffer" });
  } catch (e) {
    console.warn("GK: could not preprocess .docx page breaks, using original buffer.", e);
    return arrayBuffer;
  }
}

function readXmlParaText(p: Element): string {
  const ts = p.getElementsByTagNameNS(W_NS, "t");
  let out = "";
  for (let i = 0; i < ts.length; i++) {
    out += ts[i].textContent || "";
  }
  return out.replace(/\s+/g, " ").trim();
}

function isEnabledFlag(el: Element | null | undefined): boolean {
  if (!el) return false;
  const val = attr(el, "w:val");
  return val !== "0" && val !== "false" && val !== "off";
}

function extractPartFieldParas(partDoc: Document): PartFieldPara[] {
  const result: PartFieldPara[] = [];
  const ps = partDoc.getElementsByTagNameNS(W_NS, "p");
  for (let i = 0; i < ps.length; i++) {
    const p = ps[i];
    const normText = readXmlParaText(p);
    const fields: FieldRunInfo[] = [];
    const stack: { instr: string; inResult: boolean }[] = [];
    let visIdx = 0;

    for (let c = 0; c < p.childNodes.length; c++) {
      const node = p.childNodes[c];
      if (node.nodeType !== Node.ELEMENT_NODE) continue;
      const el = node as Element;
      if (el.localName !== "r") continue;

      const fldChars = el.getElementsByTagNameNS(W_NS, "fldChar");
      const instrTexts = el.getElementsByTagNameNS(W_NS, "instrText");
      const isFieldRun = fldChars.length > 0 || instrTexts.length > 0;

      for (let f = 0; f < fldChars.length; f++) {
        const ft = attr(fldChars[f], "w:fldCharType");
        if (ft === "begin") stack.push({ instr: "", inResult: false });
        else if (ft === "separate" && stack.length > 0) stack[stack.length - 1].inResult = true;
        else if (ft === "end" && stack.length > 0) stack.pop();
      }
      for (let it = 0; it < instrTexts.length; it++) {
        if (stack.length > 0 && !stack[stack.length - 1].inResult) {
          stack[stack.length - 1].instr += instrTexts[it].textContent || "";
        }
      }

      if (!isFieldRun) {
        const active = stack.find((frame) => frame.inResult);
        if (active) {
          const instr = active.instr;
          let kind: "PAGE" | "NUMPAGES" | null = null;
          if (/\b(?:NUMPAGES|SECTIONPAGES)\b/i.test(instr)) {
            kind = "NUMPAGES";
          } else if (/\bPAGE\b/i.test(instr) && !/\bPAGEREF\b/i.test(instr)) {
            kind = "PAGE";
          }
          if (kind) {
            const ts = el.getElementsByTagNameNS(W_NS, "t");
            let runText = "";
            for (let t = 0; t < ts.length; t++) runText += ts[t].textContent || "";
            fields.push({ visIdx, kind, cachedText: runText.trim() });
          }
        }
        visIdx++;
      }
    }

    if (fields.length > 0) {
      result.push({ normText, fields });
    }
  }
  return result;
}

async function readDocxMeta(arrayBuffer: ArrayBuffer): Promise<DocxMeta> {
  const fallback: DocxMeta = {
    normal: "Calibri",
    docDefaultFont: null,
    major: "Calibri",
    minor: "Cambria",
    keepNextStyleIds: new Set(["heading1", "heading2", "heading3", "heading4", "title", "subtitle"]),
    keepNextTexts: new Set(),
    keepNextMediaIndices: new Set(),
    boxBdrPaddingByText: new Map(),
    exactLineStyleIds: new Set(),
    hasAnyExactLineRule: false,
    tblHeaderRowsByTable: [],
    sectionsMeta: [],
    allHeaderFooterFields: [],
  };
  try {
    const JSZip = (await import("jszip")).default;
    const zip = await JSZip.loadAsync(arrayBuffer);
    const parser = new DOMParser();

    let themeMajor: string | null = null;
    let themeMinor: string | null = null;
    const themeFile = zip.file("word/theme/theme1.xml");
    if (themeFile) {
      const themeDoc = parser.parseFromString(await themeFile.async("string"), "text/xml");
      const majorFont = themeDoc.getElementsByTagNameNS(A_NS, "majorFont")[0];
      const minorFont = themeDoc.getElementsByTagNameNS(A_NS, "minorFont")[0];
      themeMajor = attr(majorFont?.getElementsByTagNameNS(A_NS, "latin")[0] ?? null, "typeface");
      themeMinor = attr(minorFont?.getElementsByTagNameNS(A_NS, "latin")[0] ?? null, "typeface");
    }

    const major = themeMajor || fallback.major;
    const minor = themeMinor || fallback.minor;

    let normalFont: string | null = null;
    let docDefaultFont: string | null = null;
    const keepNextStyleIds = new Set(fallback.keepNextStyleIds);
    const keepNextTexts = new Set<string>();
    const keepNextMediaIndices = new Set<number>();
    const boxBdrPaddingByText = new Map<string, BoxPad>();
    const exactLineStyleIds = new Set<string>();
    let hasAnyExactLineRule = false;

    const stylesFile = zip.file("word/styles.xml");
    if (stylesFile) {
      const stylesDoc = parser.parseFromString(await stylesFile.async("string"), "text/xml");
      const rPrDefault = stylesDoc.getElementsByTagNameNS(W_NS, "rPrDefault")[0];
      const defRPr = rPrDefault?.getElementsByTagNameNS(W_NS, "rPr")[0];
      docDefaultFont = readRFontsFromRPr(defRPr, major, minor);

      const styles = stylesDoc.getElementsByTagNameNS(W_NS, "style");
      for (let i = 0; i < styles.length; i++) {
        const style = styles[i];
        const styleId = attr(style, "w:styleId");
        const pPr = style.getElementsByTagNameNS(W_NS, "pPr")[0];
        if (styleId && pPr?.getElementsByTagNameNS(W_NS, "keepNext").length) {
          keepNextStyleIds.add(styleId.toLowerCase());
        }
        const spacing = pPr?.getElementsByTagNameNS(W_NS, "spacing")[0];
        if (spacing && attr(spacing, "w:lineRule") === "exact") {
          hasAnyExactLineRule = true;
          if (styleId) exactLineStyleIds.add(styleId.toLowerCase());
        }
        if (styleId === "Normal") {
          const rPr = style.getElementsByTagNameNS(W_NS, "rPr")[0];
          normalFont = readRFontsFromRPr(rPr, major, minor);
        }
      }
    }

    // Map relationship IDs -> word/header*.xml and word/footer*.xml and parse PAGE/NUMPAGES fields.
    const relTargets = new Map<string, string>();
    const relsFile = zip.file("word/_rels/document.xml.rels");
    if (relsFile) {
      const relsDoc = parser.parseFromString(await relsFile.async("string"), "text/xml");
      const rels = relsDoc.getElementsByTagName("Relationship");
      for (let i = 0; i < rels.length; i++) {
        const id = rels[i].getAttribute("Id");
        const target = rels[i].getAttribute("Target");
        if (id && target) {
          const norm = target.startsWith("/") ? target.slice(1) : `word/${target.replace(/^\.?\//, "")}`;
          relTargets.set(id, norm);
        }
      }
    }

    const partFieldsMap = new Map<string, PartFieldPara[]>();
    const allHeaderFooterFields: PartFieldPara[] = [];
    for (const fileName of Object.keys(zip.files)) {
      if (/^word\/(header|footer)\d*\.xml$/i.test(fileName)) {
        const partXml = await zip.file(fileName)!.async("string");
        const partDoc = parser.parseFromString(partXml, "text/xml");
        const fields = extractPartFieldParas(partDoc);
        partFieldsMap.set(fileName, fields);
        allHeaderFooterFields.push(...fields);
      }
    }

    // Read per-table <w:tblHeader> row indices, direct paragraph <w:keepNext>,
    // boxed <w:pBdr> internal spacing, and <w:sectPr> titlePg/header/footer metadata.
    const tblHeaderRowsByTable: Set<number>[] = [];
    const sectionsMeta: SectHeaderFooterMeta[] = [];
    const docFile = zip.file("word/document.xml");
    if (docFile) {
      const docXml = parser.parseFromString(await docFile.async("string"), "text/xml");
      const spacings = docXml.getElementsByTagNameNS(W_NS, "spacing");
      for (let i = 0; i < spacings.length; i++) {
        if (attr(spacings[i], "w:lineRule") === "exact") {
          hasAnyExactLineRule = true;
          break;
        }
      }
      const body = docXml.getElementsByTagNameNS(W_NS, "body")[0];
      if (body) {
        const bodyPs = body.getElementsByTagNameNS(W_NS, "p");
        let mediaIdx = 0;
        for (let i = 0; i < bodyPs.length; i++) {
          const p = bodyPs[i];
          const pPr = Array.from(p.childNodes).find(
            (n) => n.nodeType === Node.ELEMENT_NODE && (n as Element).localName === "pPr",
          ) as Element | undefined;
          const normText = readXmlParaText(p);
          const hasMedia =
            p.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
            p.getElementsByTagNameNS(W_NS, "pict").length > 0;

          if (pPr) {
            const kn = pPr.getElementsByTagNameNS(W_NS, "keepNext")[0];
            if (isEnabledFlag(kn)) {
              if (normText) keepNextTexts.add(normText);
              if (hasMedia) keepNextMediaIndices.add(mediaIdx);
            }

            const pBdr = pPr.getElementsByTagNameNS(W_NS, "pBdr")[0];
            if (pBdr && normText) {
              const sideVal = (side: string) => pBdr.getElementsByTagNameNS(W_NS, side)[0];
              const leftEl = sideVal("left") || sideVal("start");
              const rightEl = sideVal("right") || sideVal("end");
              const topEl = sideVal("top");
              const bottomEl = sideVal("bottom");
              const isActiveBorder = (b?: Element) => {
                if (!b) return false;
                const v = attr(b, "w:val");
                return v !== "none" && v !== "nil";
              };
              if (isActiveBorder(leftEl) || isActiveBorder(rightEl)) {
                const spacePt = (b?: Element) => {
                  if (!b) return undefined;
                  const n = parseFloat(attr(b, "w:space") || "");
                  return Number.isFinite(n) && n > 0 ? n : undefined;
                };
                boxBdrPaddingByText.set(normText, {
                  top: spacePt(topEl),
                  right: spacePt(rightEl),
                  bottom: spacePt(bottomEl),
                  left: spacePt(leftEl),
                });
              }
            }
          }
          if (hasMedia) mediaIdx++;
        }

        const tbls = body.getElementsByTagNameNS(W_NS, "tbl");
        for (let t = 0; t < tbls.length; t++) {
          const tbl = tbls[t];
          const headerSet = new Set<number>();
          let rowIndex = 0;
          for (let c = 0; c < tbl.childNodes.length; c++) {
            const child = tbl.childNodes[c];
            if (child.nodeType !== Node.ELEMENT_NODE) continue;
            const el = child as Element;
            if (el.localName !== "tr") continue;
            const trPr = Array.from(el.childNodes).find(
              (n) => n.nodeType === Node.ELEMENT_NODE && (n as Element).localName === "trPr",
            ) as Element | undefined;
            const tblHeader = trPr?.getElementsByTagNameNS(W_NS, "tblHeader")[0];
            if (isEnabledFlag(tblHeader)) {
              headerSet.add(rowIndex);
            }
            rowIndex++;
          }
          tblHeaderRowsByTable.push(headerSet);
        }

        const sectPrs = body.getElementsByTagNameNS(W_NS, "sectPr");
        for (let s = 0; s < sectPrs.length; s++) {
          const sp = sectPrs[s];
          const titlePgEl = sp.getElementsByTagNameNS(W_NS, "titlePg")[0];
          const hRefs = Array.from(sp.getElementsByTagNameNS(W_NS, "headerReference"));
          const fRefs = Array.from(sp.getElementsByTagNameNS(W_NS, "footerReference"));
          const hDef = hRefs.find((r) => attr(r, "w:type") === "default");
          const fDef = fRefs.find((r) => attr(r, "w:type") === "default");
          const hDefPath = hDef ? relTargets.get(attr(hDef, "r:id") || "") : undefined;
          const fDefPath = fDef ? relTargets.get(attr(fDef, "r:id") || "") : undefined;
          sectionsMeta.push({
            titlePg: isEnabledFlag(titlePgEl),
            hasFirstHeader: hRefs.some((r) => attr(r, "w:type") === "first"),
            hasFirstFooter: fRefs.some((r) => attr(r, "w:type") === "first"),
            hasDefaultHeader: Boolean(hDef),
            hasDefaultFooter: Boolean(fDef),
            defaultHeaderFields: hDefPath ? partFieldsMap.get(hDefPath) || [] : [],
            defaultFooterFields: fDefPath ? partFieldsMap.get(fDefPath) || [] : [],
          });
        }
      }
    }

    return {
      normal: normalFont || docDefaultFont || minor || fallback.normal,
      docDefaultFont,
      major,
      minor,
      keepNextStyleIds,
      keepNextTexts,
      keepNextMediaIndices,
      boxBdrPaddingByText,
      exactLineStyleIds,
      hasAnyExactLineRule,
      tblHeaderRowsByTable,
      sectionsMeta,
      allHeaderFooterFields,
    };
  } catch (e) {
    console.warn("GK: could not read metadata from the .docx, using defaults.", e);
    return fallback;
  }
}

function fixStylesheetsAndThemeVars(container: HTMLElement, meta: DocxMeta) {
  const normalStack = fontStack(meta.normal);
  const majorStack = fontStack(meta.major);
  const minorStack = fontStack(meta.minor);

  // Set CSS custom properties on the wrapper (and container) for all Word theme font slots.
  const targets = [
    container,
    ...Array.from(container.querySelectorAll(".docx-wrapper, section.docx")),
  ] as HTMLElement[];

  for (const el of targets) {
    el.style.setProperty("--docx-majorHAnsi-font", majorStack);
    el.style.setProperty("--docx-majorAscii-font", majorStack);
    el.style.setProperty("--docx-majorBidi-font", majorStack);
    el.style.setProperty("--docx-majorEastAsia-font", majorStack);
    el.style.setProperty("--docx-minorHAnsi-font", minorStack);
    el.style.setProperty("--docx-minorAscii-font", minorStack);
    el.style.setProperty("--docx-minorBidi-font", minorStack);
    el.style.setProperty("--docx-minorEastAsia-font", minorStack);
  }

  // Patch docx-preview's emitted <style> rules:
  // 1) Disable `hyphens: auto` which splits words without hyphens in html2canvas.
  // 2) Fix docx-preview's `lineRule="atLeast"` bug (`calc(100% + Xpt)` -> `min-height: Xpt; line-height: 1.15`).
  // 3) Fix docx-preview's default paragraph style (Normal) rPr selector bug:
  //    docx-preview emits `.docx p, p.docx_normal span { ... }` instead of targeting
  //    spans inside plain/table paragraphs, causing `.docx span` (docDefaults, e.g. 11pt)
  //    to override Normal's font-size/color/font (e.g. 9pt #2B2B2B Calibri) in table cells
  //    and unstyled paragraphs. Adding `.docx :where(p) span` (specificity 0,1,1) beats
  //    earlier `.docx span` (docDefaults) while still losing to later character/paragraph styles.
  // 4) Patch docDefaults minor-font leak on `.docx span` when Normal uses a different font.
  // 5) Fix hanging-indent tab spacing on list `:before` markers (`\9` collapses to 1 space in CSS).
  container.querySelectorAll("style").forEach((styleEl) => {
    let css = styleEl.textContent || "";
    if (!css) return;

    css = css.replace(/hyphens:\s*auto\s*;/g, "hyphens: none;");
    // Replace docx-preview's buggy `lineRule="atLeast"` (`calc(100% + Xpt)`) with
    // Word's standard unitless line-height + min-height so child spans don't crush or bloat.
    css = css.replace(
      /line-height:\s*calc\(\s*100%\s*\+\s*([0-9.]+pt)\s*\)\s*;/g,
      "min-height: $1; line-height: 1.15;",
    );
    // Fix default paragraph style (Normal) rPr selector missing `span` on `.docx p`.
    css = css.replace(
      /(\.docx\s+p)(\s*,\s*p\.[^\s,{]+\s+span\s*\{)/g,
      "$1, .docx :where(p) span$2",
    );
    if (meta.normal.toLowerCase() !== meta.minor.toLowerCase()) {
      css = css.replace(
        /(\.docx\s+span\s*\{[^}]*font-family:\s*)var\(--docx-minorHAnsi-font\)([^;]*;)/g,
        `$1${normalStack}$2`,
      );
    }

    // Fix Word list numbering hanging-indent tab stops on `:before` markers.
    const hangingByClass = new Map<string, string>();
    const numParaRe = /p\.(docx-num-[\w-]+)\s*\{([^}]*)\}/g;
    let m: RegExpExecArray | null;
    while ((m = numParaRe.exec(css)) !== null) {
      const tiMatch = m[2].match(/text-indent:\s*-([0-9.]+(?:pt|px|in|cm|mm|em))/i);
      if (tiMatch) {
        hangingByClass.set(m[1], tiMatch[1]);
      }
    }
    if (hangingByClass.size > 0) {
      css = css.replace(
        /p\.(docx-num-[\w-]+):before\s*\{([^}]*)\}/g,
        (full, cls: string, body: string) => {
          const hanging = hangingByClass.get(cls);
          if (!hanging || /background\s*:/i.test(body) || /min-width\s*:/i.test(body)) {
            return full;
          }
          // Only apply tab-stop width when suffix is a tab (`\9`) or not an explicit space (`\a0`).
          const isExplicitSpace = /content:\s*[^;]*\\a0"\s*;/i.test(body);
          if (isExplicitSpace) return full;
          const cleanedBody = body.replace(/\\9"\s*;/g, '";');
          return `p.${cls}:before {${cleanedBody}\n  display: inline-block;\n  min-width: ${hanging};\n  padding-right: 3pt;\n  box-sizing: border-box;\n  text-indent: 0;\n}`;
        },
      );
    }

    styleEl.textContent = css;
  });

  // Also fix any inline `calc(100% + Xpt)` line-height on paragraphs.
  container.querySelectorAll("p").forEach((p) => {
    const el = p as HTMLElement;
    const lh = el.style.lineHeight || "";
    const match = lh.match(/^calc\(\s*100%\s*\+\s*([0-9.]+pt)\s*\)$/i);
    if (match) {
      el.style.minHeight = match[1];
      el.style.lineHeight = "1.15";
    }
  });
}

/** Fix fonts using computed styles so paragraph/character/table styles are preserved. */
function fixFonts(container: HTMLElement, meta: DocxMeta) {
  const normalStack = fontStack(meta.normal);
  const majorStack = fontStack(meta.major);
  const minorStack = fontStack(meta.minor);

  container.querySelectorAll("span").forEach((span) => {
    const el = span as HTMLElement;
    const inlineFf = el.style.fontFamily || "";

    if (inlineFf.includes("--docx-major")) {
      el.style.fontFamily = majorStack;
      return;
    }
    if (inlineFf.includes("--docx-minor")) {
      // If docDefaults leaked minor font when Normal is a different font, only override
      // if there isn't an explicit minor theme font intended — keep minorStack if inline.
      el.style.fontFamily = minorStack;
      return;
    }
    if (inlineFf) {
      const first = firstFontName(inlineFf);
      el.style.fontFamily = fontStack(first);
      return;
    }

    // No inline font: inspect computed style (respects paragraph/character/table styles!).
    const computed = window.getComputedStyle(el).fontFamily || "";
    if (!computed || computed.includes("--docx-")) {
      el.style.fontFamily = normalStack;
      return;
    }
    const first = firstFontName(computed);
    if (!first) {
      el.style.fontFamily = normalStack;
      return;
    }
    // Only add stack if generic family fallback isn't already there.
    if (!/,\s*(sans-serif|serif|monospace)\b/i.test(computed)) {
      el.style.fontFamily = fontStack(first);
    }
  });
}

function borderToDivider(p: HTMLElement, side: "Bottom" | "Top") {
  const cs = window.getComputedStyle(p);
  const inlineW = (p.style as CSSStyleDeclaration)[`border${side}Width` as const] as string;
  const inlineS = (p.style as CSSStyleDeclaration)[`border${side}Style` as const] as string;
  const inlineC = (p.style as CSSStyleDeclaration)[`border${side}Color` as const] as string;

  const width = inlineW || cs[`border${side}Width` as const];
  const style = inlineS || cs[`border${side}Style` as const];
  const color = inlineC || cs[`border${side}Color` as const];
  const wNum = parseFloat(width);
  if (!width || !style || style === "none" || style === "hidden" || !Number.isFinite(wNum) || wNum <= 0) {
    return;
  }

  const div = document.createElement("div");
  div.className = "gk-docx-divider";
  div.setAttribute("aria-hidden", "true");
  div.style.display = "block";
  const ml = p.style.marginLeft || (cs.marginLeft && cs.marginLeft !== "0px" ? cs.marginLeft : "");
  const mr = p.style.marginRight || (cs.marginRight && cs.marginRight !== "0px" ? cs.marginRight : "");
  if (ml) div.style.marginLeft = ml;
  if (mr) div.style.marginRight = mr;
  if (!ml && !mr) div.style.width = "100%";
  // Clamp ultra-thin hairlines (<0.75pt) to min-height: 0.75pt so html2canvas never drops them at subpixel rounding.
  div.style.height = width;
  div.style.minHeight = "0.75pt";
  div.style.fontSize = "0";
  div.style.lineHeight = "0";
  div.style.backgroundColor = color || "currentColor";
  div.style.padding = "0";
  div.style.border = "0";

  if (side === "Bottom") {
    div.style.marginTop = "0";
    div.style.marginBottom = p.style.marginBottom || (cs.marginBottom !== "0px" ? cs.marginBottom : "0");
    div.style.breakBefore = "avoid";
    div.style.pageBreakBefore = "avoid";
    p.style.borderBottom = "none";
    p.style.marginBottom = "0";
    if ((parseFloat(cs.paddingBottom) || 0) < 3.5) {
      p.style.paddingBottom = "3pt";
    }
    p.style.breakAfter = "avoid";
    p.style.pageBreakAfter = "avoid";
    p.dataset.gkKeepNext = "1";
    p.dataset.gkHasBottomDivider = "1";
    div.dataset.gkKeepNext = "1";
    p.after(div);
  } else {
    div.style.marginBottom = "0";
    div.style.marginTop = p.style.marginTop || (cs.marginTop !== "0px" ? cs.marginTop : "0");
    div.style.breakAfter = "avoid";
    div.style.pageBreakAfter = "avoid";
    p.style.borderTop = "none";
    p.style.marginTop = "0";
    if ((parseFloat(cs.paddingTop) || 0) < 3.5) {
      p.style.paddingTop = "3pt";
    }
    p.style.breakBefore = "avoid";
    p.style.pageBreakBefore = "avoid";
    p.before(div);
  }
}

/**
 * In OOXML (ECMA-376 §17.4.79), <w:trPr><w:jc> aligns the table row horizontally
 * on the page (like <w:tblPr><w:jc>), NOT the text inside table cells.
 * docx-preview deletes `text-align` on <table> but forgets to delete it on <tr>,
 * causing all unaligned table cells/callouts/banners to inherit `text-align: center`.
 */
function fixTableRowAlignment(container: HTMLElement) {
  container
    .querySelectorAll("section.docx table, section.docx thead, section.docx tbody, section.docx tfoot, section.docx tr")
    .forEach((el) => {
      const h = el as HTMLElement;
      if (h.style.textAlign) {
        h.style.textAlign = "";
      }
    });
}

function isBoldElement(el: HTMLElement): boolean {
  const fw = window.getComputedStyle(el).fontWeight;
  if (fw === "bold" || parseInt(fw, 10) >= 600) return true;
  const spans = Array.from(el.querySelectorAll("span")) as HTMLElement[];
  if (spans.length === 0) return false;
  return spans.every((s) => {
    if (!s.textContent?.trim()) return true;
    const w = window.getComputedStyle(s).fontWeight;
    return w === "bold" || parseInt(w, 10) >= 600;
  });
}

function fixParagraphBordersAndKeepNext(container: HTMLElement, meta: DocxMeta) {
  // Tag table rows marked with <w:tblHeader/> in document.xml so multi-page
  // tables repeat their header rows automatically when paginated.
  const bodyTables = Array.from(container.querySelectorAll("section.docx > article table"));
  bodyTables.forEach((tbl, tIdx) => {
    const headerRows = meta.tblHeaderRowsByTable[tIdx];
    if (!headerRows || headerRows.size === 0) return;
    const directRows = Array.from(tbl.querySelectorAll(":scope > tr, :scope > tbody > tr, :scope > thead > tr"));
    directRows.forEach((tr, rIdx) => {
      if (headerRows.has(rIdx)) {
        (tr as HTMLElement).dataset.gkTblHeader = "1";
      }
    });
  });

  // Track media-only figure paragraphs inside <article> to align keepNext flags.
  let mediaIdx = 0;

  // Only inspect body paragraphs inside <article> outside tables for dividers/keepNext.
  container.querySelectorAll("section.docx > article p").forEach((p) => {
    const el = p as HTMLElement;
    const inTable = el.closest("table") !== null;
    const cs = window.getComputedStyle(el);
    const normText = (el.textContent || "").replace(/\s+/g, " ").trim();

    if (!inTable) {
      const hasLeftOrRightBorder =
        (parseFloat(cs.borderLeftWidth) || 0) > 0.1 ||
        (parseFloat(cs.borderRightWidth) || 0) > 0.1;

      if (hasLeftOrRightBorder) {
        // Callout box with left/right borders: keep all 4 borders on <p> itself
        // and apply Word's <w:pBdr w:space> internal padding so text never touches borders.
        const boxPad = meta.boxBdrPaddingByText.get(normText);
        const curTop = parseFloat(cs.paddingTop) || 0;
        const curRight = parseFloat(cs.paddingRight) || 0;
        const curBottom = parseFloat(cs.paddingBottom) || 0;
        const curLeft = parseFloat(cs.paddingLeft) || 0;
        if (curTop < 4) el.style.paddingTop = `${boxPad?.top ?? 5}pt`;
        if (curRight < 4) el.style.paddingRight = `${boxPad?.right ?? 6}pt`;
        if (curBottom < 4) el.style.paddingBottom = `${boxPad?.bottom ?? 5}pt`;
        if (curLeft < 4) el.style.paddingLeft = `${boxPad?.left ?? 7}pt`;
      } else {
        borderToDivider(el, "Bottom");
        borderToDivider(el, "Top");
      }

      const hasMedia = el.querySelector("img, svg, canvas") !== null;
      if (hasMedia) {
        if (meta.keepNextMediaIndices.has(mediaIdx)) {
          el.dataset.gkKeepNext = "1";
        }
        mediaIdx++;
      }

      if (normText && meta.keepNextTexts.has(normText)) {
        el.dataset.gkKeepNext = "1";
      }
    }

    // Check style classes for Word keepNext / Heading styles.
    for (const cls of Array.from(el.classList)) {
      const normalized = cls.replace(/^docx-/, "").replace(/-/g, "").toLowerCase();
      if (meta.keepNextStyleIds.has(normalized) || /^heading\d+$/.test(normalized)) {
        el.dataset.gkKeepNext = "1";
      }
    }

    // Keep table captions ("Table 1. ...") attached to their following table,
    // and keep short bold headings directly before a table or divider attached.
    if (normText && normText.length <= 220) {
      const next = el.nextElementSibling as HTMLElement | null;
      const nextIsTableOrDivider =
        next?.tagName === "TABLE" || next?.classList.contains("gk-docx-divider");
      if (next?.tagName === "TABLE" && /^Table\s+\d+[.:]/i.test(normText)) {
        el.dataset.gkKeepNext = "1";
      } else if (nextIsTableOrDivider && normText.length <= 140 && isBoldElement(el)) {
        el.dataset.gkKeepNext = "1";
      }
    }
  });

  // Also convert top/bottom borders on header/footer paragraphs into clean divider
  // elements with proper padding so html2canvas never draws them across descenders.
  container.querySelectorAll("section.docx > header p, section.docx > footer p").forEach((p) => {
    const el = p as HTMLElement;
    if (el.closest("table")) return;
    const cs = window.getComputedStyle(el);
    const hasLeftOrRightBorder =
      (parseFloat(cs.borderLeftWidth) || 0) > 0.1 ||
      (parseFloat(cs.borderRightWidth) || 0) > 0.1;
    if (!hasLeftOrRightBorder) {
      borderToDivider(el, "Bottom");
      borderToDivider(el, "Top");
    }
  });
}

function fixParagraphLineHeightsAndBoxGaps(container: HTMLElement, meta: DocxMeta) {
  container.querySelectorAll("p").forEach((p) => {
    const el = p as HTMLElement;
    const text = (el.textContent || "").replace(/[\s\u00A0]/g, "");
    if (!text) return;

    let isExact = false;
    for (const cls of Array.from(el.classList)) {
      const normalized = cls.replace(/^docx-/, "").replace(/-/g, "").toLowerCase();
      if (meta.exactLineStyleIds.has(normalized)) {
        isExact = true;
        break;
      }
    }

    const pCs = window.getComputedStyle(el);
    let maxFontPx = parseFloat(pCs.fontSize) || 0;
    el.querySelectorAll("span").forEach((s) => {
      if (!(s.textContent || "").trim()) return;
      const fs = parseFloat(window.getComputedStyle(s).fontSize);
      if (Number.isFinite(fs) && fs > maxFontPx) maxFontPx = fs;
    });

    const next = el.nextElementSibling as HTMLElement | null;
    const beforeBoxOrDivider =
      next?.tagName === "TABLE" ||
      next?.classList.contains("gk-docx-divider") ||
      el.dataset.gkHasBottomDivider === "1";

    // Only lift compressed line-heights (<1.04, or <1.12 directly above a box/divider)
    // so normal Word spacing such as 1.10 is preserved without vertical page bloat.
    const minRatio = beforeBoxOrDivider ? 1.10 : 1.04;
    const targetRatio = beforeBoxOrDivider ? 1.15 : 1.10;

    if (!isExact && maxFontPx > 0 && pCs.lineHeight !== "normal") {
      const lhPx = parseFloat(pCs.lineHeight);
      if (Number.isFinite(lhPx) && lhPx < maxFontPx * minRatio) {
        el.style.lineHeight = String(targetRatio);
        const mhPx = parseFloat(pCs.minHeight);
        if (Number.isFinite(mhPx) && mhPx > 0 && mhPx < maxFontPx * targetRatio) {
          el.style.minHeight = `${(maxFontPx * targetRatio * 0.75).toFixed(2)}pt`;
        }
      }
    }

    if (!isExact && beforeBoxOrDivider) {
      el.querySelectorAll("span").forEach((s) => {
        const spanEl = s as HTMLElement;
        const sCs = window.getComputedStyle(spanEl);
        const sFs = parseFloat(sCs.fontSize) || 0;
        if (sCs.lineHeight !== "normal" && sFs > 0) {
          const sLh = parseFloat(sCs.lineHeight);
          if (Number.isFinite(sLh) && sLh < sFs * minRatio) {
            spanEl.style.lineHeight = String(targetRatio);
          }
        }
      });
    }

    // Ensure a paragraph directly before a <table> (e.g. "1. Note.java ...")
    // keeps clean vertical separation above the box's top border.
    if (next?.tagName === "TABLE") {
      const mbPx = parseFloat(window.getComputedStyle(el).marginBottom) || 0;
      if (mbPx < 5.5) {
        el.style.marginBottom = "4pt";
      }
    }
  });
}

function isMonospaceParagraph(p: HTMLElement): boolean {
  const spans = Array.from(p.querySelectorAll("span")) as HTMLElement[];
  if (spans.length === 0) return false;
  let hasText = false;
  for (const s of spans) {
    if (!(s.textContent || "").length) continue;
    hasText = true;
    const ff = s.style.fontFamily || window.getComputedStyle(s).fontFamily || "";
    if (!isMonospaceFont(ff)) return false;
  }
  return hasText;
}

/**
 * Fix monospace (code / ASCII-art / UML) alignment and prevent awkward
 * wrapping of 85-100 char code lines when fallback fonts are wider than Consolas.
 */
function fixMonospace(container: HTMLElement) {
  container.querySelectorAll("span").forEach((span) => {
    const el = span as HTMLElement;
    const ff = el.style.fontFamily || window.getComputedStyle(el).fontFamily || "";
    if (!isMonospaceFont(ff)) return;

    el.style.whiteSpace = "pre";
    el.style.overflowWrap = "normal";
    el.style.wordBreak = "normal";

    const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    const textNodes: Text[] = [];
    while (walker.nextNode()) textNodes.push(walker.currentNode as Text);
    textNodes.forEach((node) => {
      node.data = node.data.replace(/ /g, "\u00A0");
    });
  });

  // Prevent inter-span line breaks on pure-monospace code/UML paragraphs, and
  // gently shrink-to-fit any code/UML container whose lines slightly overflow
  // because the machine's fallback monospace font is wider than Consolas.
  const blockParents = new Set<HTMLElement>();
  const monoParagraphs: HTMLElement[] = [];

  // Pre-clamp tables to their container width before applying `white-space: pre`
  // so `table-layout: auto` tables cannot widen past the page margin.
  const articleWidthCache = new Map<HTMLElement, number>();
  const getArticleMaxRight = (el: HTMLElement): number => {
    const article = el.closest("article") as HTMLElement | null;
    if (!article) return Infinity;
    let right = articleWidthCache.get(article);
    if (right === undefined) {
      const acs = window.getComputedStyle(article);
      right = article.getBoundingClientRect().right - (parseFloat(acs.paddingRight) || 0);
      articleWidthCache.set(article, right);
    }
    return right;
  };

  container.querySelectorAll("p").forEach((p) => {
    const el = p as HTMLElement;
    if (!isMonospaceParagraph(el)) return;
    const tbl = el.closest("table") as HTMLElement | null;
    if (tbl) {
      tbl.style.maxWidth = "100%";
      const rows = Array.from(tbl.querySelectorAll(":scope > tr, :scope > tbody > tr")) as HTMLTableRowElement[];
      if (rows.length > 0 && rows.every((r) => r.cells.length === 1)) {
        tbl.style.tableLayout = "fixed";
        if (!tbl.style.width) tbl.style.width = "100%";
      }
    }
    el.style.whiteSpace = "pre";
    el.style.overflowWrap = "normal";
    el.style.wordBreak = "normal";
    monoParagraphs.push(el);
    if (el.parentElement) blockParents.add(el.parentElement);
  });

  for (const parent of Array.from(blockParents)) {
    const ps = Array.from(parent.children).filter((c) =>
      monoParagraphs.includes(c as HTMLElement),
    ) as HTMLElement[];
    if (ps.length === 0) continue;

    const cs = window.getComputedStyle(parent);
    const pRect = parent.getBoundingClientRect();
    const maxRight = Math.min(
      pRect.right - (parseFloat(cs.paddingRight) || 0),
      getArticleMaxRight(parent),
    );
    const availWidth = maxRight - (pRect.left + (parseFloat(cs.paddingLeft) || 0));
    if (availWidth <= 40) continue;

    let maxModerateWidth = 0;
    const hugeLines: HTMLElement[] = [];
    for (const p of ps) {
      const pLeftOffset = Math.max(0, p.getBoundingClientRect().left - (pRect.left + (parseFloat(cs.paddingLeft) || 0)));
      const w = p.scrollWidth + pLeftOffset;
      if (w > availWidth * 1.48) {
        hugeLines.push(p);
      } else if (w > maxModerateWidth) {
        maxModerateWidth = w;
      }
    }

    // Long prose/log lines (>1.48x width) wrap cleanly instead of shrinking tiny.
    for (const p of hugeLines) {
      p.style.whiteSpace = "pre-wrap";
      p.style.overflowWrap = "break-word";
    }

    if (maxModerateWidth > availWidth + 1) {
      const ratio = availWidth / maxModerateWidth;
      const scale = Math.max(0.76, ratio * 0.985);
      for (const p of ps) {
        if (hugeLines.includes(p)) continue;
        p.querySelectorAll("span").forEach((span) => {
          const s = span as HTMLElement;
          const curPx = parseFloat(window.getComputedStyle(s).fontSize);
          if (Number.isFinite(curPx) && curPx > 0) {
            const nextPt = Math.max(6.5, curPx * 0.75 * scale);
            s.style.fontSize = `${nextPt.toFixed(2)}pt`;
          }
        });
      }
    }
  }
}

function tagHeaderFooterFieldSpans(root: Element, fieldsList: PartFieldPara[]) {
  if (fieldsList.length === 0) return;
  const ps = root.querySelectorAll("p");
  ps.forEach((p) => {
    const pText = (p.textContent || "").replace(/\s+/g, " ").trim();
    const match =
      fieldsList.find((f) => f.normText === pText) ||
      (fieldsList.length === 1 ? fieldsList[0] : undefined);
    if (!match) return;

    const spans = Array.from(p.children).filter((c) => c.tagName === "SPAN") as HTMLElement[];
    for (const f of match.fields) {
      const candidate = spans[f.visIdx];
      if (candidate) {
        const cur = (candidate.textContent || "").trim();
        if (!f.cachedText || cur === f.cachedText || /^\d+$/.test(cur)) {
          candidate.dataset.gkField = f.kind;
          continue;
        }
      }
      // Fallback: match the first span whose text equals cachedText inside this paragraph.
      if (f.cachedText) {
        const byText = spans.find(
          (s) => !s.dataset.gkField && (s.textContent || "").trim() === f.cachedText,
        );
        if (byText) byText.dataset.gkField = f.kind;
      }
    }
  });
}

function fixHeaderFooterFirstPageAndFields(container: HTMLElement, meta: DocxMeta) {
  const sections = Array.from(container.querySelectorAll("section.docx")) as HTMLElement[];
  if (sections.length === 0) return;

  // 1) Tag dynamic PAGE / NUMPAGES spans inside all rendered headers and footers.
  for (const sec of sections) {
    const header = sec.querySelector(":scope > header");
    const footer = sec.querySelector(":scope > footer");
    if (header) tagHeaderFooterFieldSpans(header, meta.allHeaderFooterFields);
    if (footer) tagHeaderFooterFieldSpans(footer, meta.allHeaderFooterFields);
  }

  // 2) Honor <w:titlePg/> when a Word section omits <w:footerReference w:type="first"/>
  //    or <w:headerReference w:type="first"/> (docx-preview wrongly falls back to "default").
  const firstSect = meta.sectionsMeta[0];
  if (firstSect?.titlePg) {
    const sec0 = sections[0];
    if (!firstSect.hasFirstFooter && firstSect.hasDefaultFooter) {
      const footer0 = sec0.querySelector(":scope > footer") as HTMLElement | null;
      if (footer0) {
        // Stash a clone of the default footer so single-section pagination can reuse it on pages 2+.
        (sec0 as HTMLElement & { __gkContFooter?: HTMLElement }).__gkContFooter =
          footer0.cloneNode(true) as HTMLElement;
        footer0.innerHTML = "";
      }
    }
    if (!firstSect.hasFirstHeader && firstSect.hasDefaultHeader) {
      const header0 = sec0.querySelector(":scope > header") as HTMLElement | null;
      if (header0) {
        (sec0 as HTMLElement & { __gkContHeader?: HTMLElement }).__gkContHeader =
          header0.cloneNode(true) as HTMLElement;
        header0.innerHTML = "";
      }
    }
  }
}

/**
 * Run all fidelity fixes on a container that docx-preview has just rendered.
 * Call once, right after renderAsync, before pagination, preview, Download PDF,
 * or window.print() — all paths share the same fixed DOM.
 */
export async function fixRenderedDocx(
  container: HTMLElement,
  arrayBuffer: ArrayBuffer,
): Promise<void> {
  const meta = await readDocxMeta(arrayBuffer);
  fixStylesheetsAndThemeVars(container, meta);
  fixTableRowAlignment(container);
  fixFonts(container, meta);
  fixHeaderFooterFirstPageAndFields(container, meta);
  fixParagraphBordersAndKeepNext(container, meta);
  fixParagraphLineHeightsAndBoxGaps(container, meta);
  fixMonospace(container);
}
