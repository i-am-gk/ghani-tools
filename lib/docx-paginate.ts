/**
 * DOM-level paginator for docx-preview output.
 *
 * Splits overflowing <section class="docx"> elements into exact page-sized
 * <section class="docx"> pages in the live DOM BEFORE preview, Download PDF,
 * or window.print() runs:
 *  - Optionally keeps MS Word's <w:lastRenderedPageBreak/> page boundaries
 *    when present (gently fitting <=16% browser font-metric drift per page).
 *  - Repeats <header> and <footer> on continuation pages with original margins.
 *  - Keeps headings, dividers, and <w:keepNext> titles attached to their
 *    following table/content — never stranding a heading alone on a page.
 *  - Expands <br>-separated paragraphs inside oversized single-cell code boxes
 *    so multi-page code boxes split cleanly at line boundaries without clipping.
 *  - Splits multi-page tables cleanly at <tr> boundaries, repeating
 *    <w:tblHeader> header rows.
 */

export type PaginateOptions = {
  fitWordPages?: boolean;
};

function isEmptySpacer(el: Element): boolean {
  if (el.tagName !== "P") return false;
  if (el.querySelector("img, svg, table, canvas")) return false;
  const text = (el.textContent || "").replace(/[\s\u00A0]/g, "");
  if (text.length > 0) return false;
  const cs = window.getComputedStyle(el);
  if (
    parseFloat(cs.borderTopWidth) > 0 ||
    parseFloat(cs.borderBottomWidth) > 0 ||
    parseFloat(cs.borderLeftWidth) > 0 ||
    parseFloat(cs.borderRightWidth) > 0
  ) {
    return false;
  }
  const bg = cs.backgroundColor;
  if (bg && bg !== "transparent" && bg !== "rgba(0, 0, 0, 0)") return false;
  return true;
}

function measureTargetPageHeightPx(section: HTMLElement): number {
  const probe = section.cloneNode(false) as HTMLElement;
  probe.style.height = section.style.minHeight || "792pt";
  probe.style.minHeight = section.style.minHeight || "792pt";
  probe.style.position = "absolute";
  probe.style.visibility = "hidden";
  probe.style.pointerEvents = "none";
  section.parentElement?.insertBefore(probe, section);
  const h = probe.getBoundingClientRect().height;
  probe.remove();
  return h > 0 ? h : 1056;
}

type PageShell = {
  section: HTMLElement;
  article: HTMLElement;
};

function createPageShell(
  templateSection: HTMLElement,
  templateArticle: HTMLElement,
  headerTemplate: HTMLElement | null,
  footerTemplate: HTMLElement | null,
): PageShell {
  const sec = templateSection.cloneNode(false) as HTMLElement;
  sec.style.height = "auto";
  if (headerTemplate) {
    sec.appendChild(headerTemplate.cloneNode(true));
  }
  const art = templateArticle.cloneNode(false) as HTMLElement;
  sec.appendChild(art);
  if (footerTemplate) {
    sec.appendChild(footerTemplate.cloneNode(true));
  }
  return { section: sec, article: art };
}

function fitsWithinPage(section: HTMLElement, targetHeightPx: number): boolean {
  return section.getBoundingClientRect().height <= targetHeightPx + 1.5;
}

function cloneTableShell(table: HTMLTableElement): {
  table: HTMLTableElement;
  tbody: HTMLTableSectionElement;
} {
  const cloned = table.cloneNode(false) as HTMLTableElement;
  const colgroup = table.querySelector(":scope > colgroup");
  if (colgroup) cloned.appendChild(colgroup.cloneNode(true));
  const tbody = document.createElement("tbody");
  cloned.appendChild(tbody);
  return { table: cloned, tbody };
}

function getTableRows(table: HTMLTableElement): HTMLTableRowElement[] {
  const rows: HTMLTableRowElement[] = [];
  for (const child of Array.from(table.children)) {
    if (child.tagName === "TR") {
      rows.push(child as HTMLTableRowElement);
    } else if (
      child.tagName === "THEAD" ||
      child.tagName === "TBODY" ||
      child.tagName === "TFOOT"
    ) {
      for (const r of Array.from(child.children)) {
        if (r.tagName === "TR") rows.push(r as HTMLTableRowElement);
      }
    }
  }
  return rows;
}

/** Group consecutive keepNext elements (headings, dividers, keepNext titles) with the following element. */
function buildFlowUnits(elements: HTMLElement[]): HTMLElement[][] {
  const units: HTMLElement[][] = [];
  let i = 0;
  while (i < elements.length) {
    const group: HTMLElement[] = [elements[i]];
    while (
      i < elements.length - 1 &&
      (elements[i].dataset.gkKeepNext === "1" ||
        elements[i].classList.contains("gk-docx-divider"))
    ) {
      i++;
      group.push(elements[i]);
    }
    units.push(group);
    i++;
  }
  return units;
}

function hasVisibleContent(article: HTMLElement): boolean {
  return Array.from(article.children).some((c) => !isEmptySpacer(c));
}

/**
 * Gently compact vertical spacing (and slightly scale font if still 1-4% over)
 * inside `scope` so a section/unit that barely overflows Word's page height
 * due to browser font metric differences fits cleanly on 1 page.
 */
function compactContainerToFit(
  section: HTMLElement,
  scope: HTMLElement,
  targetHeightPx: number,
  maxOverflowRatio: number,
): boolean {
  const curH = section.getBoundingClientRect().height;
  if (curH <= targetHeightPx + 1.5) return true;
  if (curH > targetHeightPx * maxOverflowRatio) return false;

  const pSnapshots: { el: HTMLElement; lh: string; mt: string; mb: string; mh: string }[] = [];
  const tdSnapshots: { el: HTMLElement; pt: string; pb: string }[] = [];
  const spanSnapshots: { el: HTMLElement; fs: string }[] = [];

  const ratio = targetHeightPx / curH;

  scope.querySelectorAll("td, th").forEach((cell) => {
    const el = cell as HTMLElement;
    const cs = window.getComputedStyle(el);
    tdSnapshots.push({ el, pt: el.style.paddingTop, pb: el.style.paddingBottom });
    const pt = parseFloat(cs.paddingTop) || 0;
    const pb = parseFloat(cs.paddingBottom) || 0;
    if (pt > 4) el.style.paddingTop = `${Math.max(3.5, pt * 0.8).toFixed(1)}px`;
    if (pb > 4) el.style.paddingBottom = `${Math.max(3.5, pb * 0.8).toFixed(1)}px`;
  });

  scope.querySelectorAll("p").forEach((p) => {
    const el = p as HTMLElement;
    const cs = window.getComputedStyle(el);
    const inTable = el.closest("table") !== null;
    pSnapshots.push({
      el,
      lh: el.style.lineHeight,
      mt: el.style.marginTop,
      mb: el.style.marginBottom,
      mh: el.style.minHeight,
    });
    const mt = parseFloat(cs.marginTop) || 0;
    const mb = parseFloat(cs.marginBottom) || 0;
    if (mt > 1.5) el.style.marginTop = `${(mt * 0.8).toFixed(1)}px`;
    if (mb > 1.5) el.style.marginBottom = `${(mb * 0.8).toFixed(1)}px`;

    const fs = parseFloat(cs.fontSize) || 14;
    const lh = cs.lineHeight === "normal" ? fs * 1.2 : parseFloat(cs.lineHeight);
    const minLhRatio = inTable ? 1.07 : 1.03;
    if (Number.isFinite(lh) && lh > fs * (minLhRatio + 0.01)) {
      const targetLh = Math.max(minLhRatio, (lh / fs) * Math.min(0.96, ratio));
      el.style.lineHeight = targetLh.toFixed(3);
    }
    const mh = parseFloat(cs.minHeight);
    if (Number.isFinite(mh) && mh > 0) {
      el.style.minHeight = `${Math.max(6, mh * ratio).toFixed(1)}px`;
    }
  });

  if (fitsWithinPage(section, targetHeightPx)) return true;

  // Mild font-size scale fallback (at most down to 92%) if spacing alone wasn't quite enough.
  const remainH = section.getBoundingClientRect().height;
  if (remainH <= targetHeightPx * 1.09) {
    const fontScale = Math.max(0.92, (targetHeightPx / remainH) * 0.99);
    scope.querySelectorAll("p, span").forEach((node) => {
      const el = node as HTMLElement;
      const curPx = parseFloat(window.getComputedStyle(el).fontSize);
      if (Number.isFinite(curPx) && curPx > 6) {
        spanSnapshots.push({ el, fs: el.style.fontSize });
        el.style.fontSize = `${(curPx * fontScale).toFixed(2)}px`;
      }
    });
    if (fitsWithinPage(section, targetHeightPx)) return true;
  }

  // Revert cleanly if it still could not fit.
  for (const s of spanSnapshots) s.el.style.fontSize = s.fs;
  for (const p of pSnapshots) {
    p.el.style.lineHeight = p.lh;
    p.el.style.marginTop = p.mt;
    p.el.style.marginBottom = p.mb;
    p.el.style.minHeight = p.mh;
  }
  for (const td of tdSnapshots) {
    td.el.style.paddingTop = td.pt;
    td.el.style.paddingBottom = td.pb;
  }
  return false;
}

/**
 * Measure if a unit fits on a completely empty page (or within 8% compact tolerance
 * for a single table/code box that barely spills 2-3 lines past a full page).
 */
function fitsOnBlankPage(
  unit: HTMLElement[],
  wrapper: HTMLElement,
  templateSection: HTMLElement,
  templateArticle: HTMLElement,
  headerTemplate: HTMLElement | null,
  footerTemplate: HTMLElement | null,
  targetHeightPx: number,
): { fits: boolean; needsCompact: boolean } {
  const probe = createPageShell(
    templateSection,
    templateArticle,
    headerTemplate,
    footerTemplate,
  );
  probe.section.style.position = "absolute";
  probe.section.style.visibility = "hidden";
  probe.section.style.pointerEvents = "none";
  wrapper.appendChild(probe.section);
  for (const el of unit) {
    probe.article.appendChild(el.cloneNode(true));
  }
  if (fitsWithinPage(probe.section, targetHeightPx)) {
    probe.section.remove();
    return { fits: true, needsCompact: false };
  }
  const hasTable = unit.some((el) => el.tagName === "TABLE");
  const canCompact =
    hasTable && compactContainerToFit(probe.section, probe.article, targetHeightPx, 1.08);
  probe.section.remove();
  return { fits: canCompact, needsCompact: canCompact };
}

/**
 * Split a node tree at `<br>` elements (and `\n` inside preformatted text nodes)
 * so single-paragraph Shift+Enter code blocks can paginate cleanly line-by-line.
 */
function splitNodeAtBreaks(node: Node, inPre: boolean): Node[][] {
  if (node.nodeType === Node.TEXT_NODE) {
    const raw = node.nodeValue || "";
    if (inPre && raw.includes("\n")) {
      return raw.split("\n").map((part) => (part ? [document.createTextNode(part)] : []));
    }
    return [[node.cloneNode(false)]];
  }
  if (node.nodeType === Node.ELEMENT_NODE) {
    const el = node as HTMLElement;
    if (el.tagName === "BR") {
      return [[], []];
    }
    const ws = el.style?.whiteSpace || "";
    const childPre = inPre || ws === "pre" || ws === "pre-wrap";
    const lines: Node[][] = [[]];
    for (const child of Array.from(el.childNodes)) {
      const sub = splitNodeAtBreaks(child, childPre);
      lines[lines.length - 1].push(...sub[0]);
      for (let k = 1; k < sub.length; k++) {
        lines.push([...sub[k]]);
      }
    }
    return lines.map((nodes) => {
      if (nodes.length === 0) return [];
      const wrap = el.cloneNode(false) as HTMLElement;
      nodes.forEach((n) => wrap.appendChild(n));
      return [wrap];
    });
  }
  return [[node.cloneNode(true)]];
}

function expandBreakParagraphs(cell: HTMLElement) {
  const children = Array.from(cell.children) as HTMLElement[];
  for (const child of children) {
    if (child.tagName !== "P") continue;
    const hasBr = child.querySelector("br") !== null;
    const ws = child.style?.whiteSpace || window.getComputedStyle(child).whiteSpace || "";
    const inPre = ws === "pre" || ws === "pre-wrap";
    const hasNewline = inPre && (child.textContent || "").includes("\n");
    if (!hasBr && !hasNewline) continue;

    const flatLines: Node[][] = [[]];
    for (const cNode of Array.from(child.childNodes)) {
      const sub = splitNodeAtBreaks(cNode, inPre);
      flatLines[flatLines.length - 1].push(...sub[0]);
      for (let k = 1; k < sub.length; k++) {
        flatLines.push([...sub[k]]);
      }
    }
    if (flatLines.length <= 1) continue;

    const origMarginBottom = child.style.marginBottom;
    const frag = document.createDocumentFragment();
    flatLines.forEach((nodes, idx) => {
      const pClone = child.cloneNode(false) as HTMLElement;
      if (idx > 0) pClone.style.marginTop = "0";
      if (idx < flatLines.length - 1) {
        pClone.style.marginBottom = "0";
      } else {
        pClone.style.marginBottom = origMarginBottom;
      }
      nodes.forEach((n) => pClone.appendChild(n));
      frag.appendChild(pClone);
    });
    child.replaceWith(frag);
  }
}

/**
 * Split a single-cell oversized table (such as a multi-page code box)
 * by distributing the cell's child paragraphs across cloned table boxes,
 * keeping `prefix` attached to the start of the box.
 */
function placeOversizedSingleCellTable(
  prefix: HTMLElement[],
  table: HTMLTableElement,
  row: HTMLTableRowElement,
  cell: HTMLTableCellElement,
  pages: PageShell[],
  createNextPage: () => PageShell,
  targetHeightPx: number,
) {
  expandBreakParagraphs(cell);
  const cellChildren = Array.from(cell.children) as HTMLElement[];

  if (cellChildren.length <= 1) {
    let page = pages[pages.length - 1];
    if (hasVisibleContent(page.article)) {
      page = createNextPage();
    }
    for (const p of prefix) page.article.appendChild(p);
    page.article.appendChild(table);
    return;
  }

  let idx = 0;
  let isFirstSlice = true;

  while (idx < cellChildren.length) {
    let page = pages[pages.length - 1];
    const hadPriorContent = hasVisibleContent(page.article);
    const sliceStartIdx = idx;

    const activePrefix = isFirstSlice ? prefix : [];
    for (const p of activePrefix) page.article.appendChild(p);

    const { table: tblClone, tbody } = cloneTableShell(table);
    const trClone = row.cloneNode(false) as HTMLTableRowElement;
    const tdClone = cell.cloneNode(false) as HTMLTableCellElement;
    trClone.appendChild(tdClone);
    tblClone.appendChild(tbody);
    tbody.appendChild(trClone);
    page.article.appendChild(tblClone);

    let placedInBox = 0;
    while (idx < cellChildren.length) {
      const child = cellChildren[idx];
      if (placedInBox === 0 && isEmptySpacer(child)) {
        idx++;
        continue;
      }
      tdClone.appendChild(child);
      if (fitsWithinPage(page.section, targetHeightPx)) {
        placedInBox++;
        idx++;
      } else {
        tdClone.removeChild(child);
        break;
      }
    }

    const minFirstLines = Math.min(4, cellChildren.length);
    if (hadPriorContent && placedInBox < minFirstLines && idx < cellChildren.length) {
      // Do not strand a heading + tiny sliver at the bottom of a page:
      // pull the placed items back, remove prefix + empty box, and start fresh on next page.
      while (tdClone.firstChild) {
        tdClone.removeChild(tdClone.lastChild!);
      }
      idx = sliceStartIdx;
      tblClone.remove();
      for (const p of activePrefix) p.remove();
      createNextPage();
      continue;
    }

    if (placedInBox === 0 && idx < cellChildren.length) {
      if (hadPriorContent) {
        tblClone.remove();
        for (const p of activePrefix) p.remove();
        createNextPage();
        continue;
      }
      // Already on an empty page and first line still overflows: place it forcibly to guarantee progress.
      tdClone.appendChild(cellChildren[idx]);
      idx++;
    } else if (placedInBox === 0) {
      tblClone.remove();
      for (const p of activePrefix) p.remove();
      break;
    }

    isFirstSlice = false;
    if (idx < cellChildren.length) {
      createNextPage();
    }
  }
}

/**
 * Split a multi-page table across pages at <tr> boundaries, repeating
 * <w:tblHeader> rows when present and keeping `prefix` attached to the first rows.
 */
function placeOversizedTable(
  prefix: HTMLElement[],
  table: HTMLTableElement,
  pages: PageShell[],
  createNextPage: () => PageShell,
  targetHeightPx: number,
) {
  const rows = getTableRows(table);
  if (rows.length === 0) {
    let page = pages[pages.length - 1];
    if (hasVisibleContent(page.article)) page = createNextPage();
    for (const p of prefix) page.article.appendChild(p);
    page.article.appendChild(table);
    return;
  }

  if (rows.length === 1 && rows[0].cells.length === 1) {
    placeOversizedSingleCellTable(
      prefix,
      table,
      rows[0],
      rows[0].cells[0],
      pages,
      createNextPage,
      targetHeightPx,
    );
    return;
  }

  const headerRows: HTMLTableRowElement[] = [];
  let dataStart = 0;
  while (
    dataStart < rows.length - 1 &&
    rows[dataStart].dataset.gkTblHeader === "1"
  ) {
    headerRows.push(rows[dataStart]);
    dataStart++;
  }

  let rowIdx = dataStart;
  let pendingPrefix = [...prefix];

  while (rowIdx < rows.length) {
    let page = pages[pages.length - 1];
    const hadPriorContent = hasVisibleContent(page.article);
    for (const p of pendingPrefix) page.article.appendChild(p);

    const { table: tblClone, tbody } = cloneTableShell(table);
    for (const hRow of headerRows) {
      tbody.appendChild(hRow.cloneNode(true));
    }
    page.article.appendChild(tblClone);

    let placedDataRows = 0;
    while (rowIdx < rows.length) {
      const r = rows[rowIdx];
      tbody.appendChild(r);
      if (fitsWithinPage(page.section, targetHeightPx)) {
        placedDataRows++;
        rowIdx++;
      } else {
        tbody.removeChild(r);
        break;
      }
    }

    const minRowsWithPrior = Math.min(2, rows.length - dataStart);
    if (hadPriorContent && placedDataRows < minRowsWithPrior && rowIdx < rows.length) {
      // Pull rows back and move prefix + table start cleanly to the next page.
      rowIdx -= placedDataRows;
      tblClone.remove();
      for (const p of pendingPrefix) p.remove();
      createNextPage();
      continue;
    }

    if (placedDataRows === 0) {
      tblClone.remove();
      for (const p of pendingPrefix) p.remove();

      if (hadPriorContent) {
        createNextPage();
      } else {
        const singleRow = rows[rowIdx];
        if (singleRow.cells.length === 1) {
          const usedPrefix = pendingPrefix;
          pendingPrefix = [];
          placeOversizedSingleCellTable(
            usedPrefix,
            table,
            singleRow,
            singleRow.cells[0],
            pages,
            createNextPage,
            targetHeightPx,
          );
          rowIdx++;
          if (rowIdx < rows.length) createNextPage();
        } else {
          for (const p of pendingPrefix) page.article.appendChild(p);
          pendingPrefix = [];
          const fallback = cloneTableShell(table);
          for (const hRow of headerRows) {
            fallback.tbody.appendChild(hRow.cloneNode(true));
          }
          fallback.tbody.appendChild(singleRow);
          page.article.appendChild(fallback.table);
          rowIdx++;
          if (rowIdx < rows.length) createNextPage();
        }
      }
    } else {
      pendingPrefix = [];
      if (rowIdx < rows.length) {
        createNextPage();
      }
    }
  }
}

function paginateSingleSection(
  wrapper: HTMLElement,
  section: HTMLElement,
  options: PaginateOptions,
  fallbackContHeader: HTMLElement | null,
  fallbackContFooter: HTMLElement | null,
): HTMLElement[] {
  const targetHeightPx = measureTargetPageHeightPx(section);
  if (fitsWithinPage(section, targetHeightPx)) {
    section.style.height = section.style.minHeight || `${targetHeightPx}px`;
    return [section];
  }

  // If the .docx contains MS Word's <w:lastRenderedPageBreak/> boundaries and
  // this page only slightly overflows due to browser font metrics, fit it 1-to-1.
  if (options.fitWordPages) {
    const article = section.querySelector(":scope > article") as HTMLElement | null;
    if (article && compactContainerToFit(section, article, targetHeightPx, 1.16)) {
      section.style.height = section.style.minHeight || `${targetHeightPx}px`;
      return [section];
    }
  }

  const headerTemplate = section.querySelector(":scope > header") as HTMLElement | null;
  const footerTemplate = section.querySelector(":scope > footer") as HTMLElement | null;
  const secExtra = section as HTMLElement & {
    __gkContHeader?: HTMLElement;
    __gkContFooter?: HTMLElement;
  };
  const contHeaderTemplate =
    secExtra.__gkContHeader ||
    (!(headerTemplate?.textContent || "").trim() ? fallbackContHeader : null) ||
    headerTemplate;
  const contFooterTemplate =
    secExtra.__gkContFooter ||
    (!(footerTemplate?.textContent || "").trim() ? fallbackContFooter : null) ||
    footerTemplate;
  const articles = Array.from(section.querySelectorAll(":scope > article")) as HTMLElement[];

  if (articles.length === 0) {
    section.style.height = section.style.minHeight || `${targetHeightPx}px`;
    return [section];
  }

  const templateArticle = articles[0];
  const allChildren: HTMLElement[] = [];
  for (const art of articles) {
    for (const child of Array.from(art.children)) {
      allChildren.push(child as HTMLElement);
    }
  }

  while (allChildren.length > 0 && isEmptySpacer(allChildren[allChildren.length - 1])) {
    allChildren.pop();
  }

  if (allChildren.length === 0) {
    section.style.height = section.style.minHeight || `${targetHeightPx}px`;
    return [section];
  }

  const units = buildFlowUnits(allChildren);
  const pages: PageShell[] = [];

  function createNextPage(): PageShell {
    const isFirstPageOfSection = pages.length === 0;
    const shell = createPageShell(
      section,
      templateArticle,
      isFirstPageOfSection ? headerTemplate : contHeaderTemplate,
      isFirstPageOfSection ? footerTemplate : contFooterTemplate,
    );
    wrapper.insertBefore(shell.section, section);
    pages.push(shell);
    return shell;
  }

  createNextPage();

  for (const unit of units) {
    let page = pages[pages.length - 1];

    if (!hasVisibleContent(page.article) && unit.every((el) => isEmptySpacer(el))) {
      continue;
    }

    for (const el of unit) page.article.appendChild(el);
    if (fitsWithinPage(page.section, targetHeightPx)) {
      continue;
    }

    // If this unit barely overflowed an otherwise empty page (<=8%), compact the table slightly to keep it whole.
    if (!hasVisibleContent(page.article) || page.article.children.length === unit.length) {
      const hasTable = unit.some((el) => el.tagName === "TABLE");
      if (hasTable && compactContainerToFit(page.section, page.article, targetHeightPx, 1.08)) {
        continue;
      }
    }

    for (const el of unit) el.remove();

    const blankCheck = hasVisibleContent(page.article)
      ? fitsOnBlankPage(
          unit,
          wrapper,
          section,
          templateArticle,
          contHeaderTemplate,
          contFooterTemplate,
          targetHeightPx,
        )
      : { fits: false, needsCompact: false };

    if (hasVisibleContent(page.article) && blankCheck.fits) {
      const nextPage = createNextPage();
      for (const el of unit) {
        if (!hasVisibleContent(nextPage.article) && isEmptySpacer(el)) continue;
        nextPage.article.appendChild(el);
      }
      if (blankCheck.needsCompact) {
        compactContainerToFit(nextPage.section, nextPage.article, targetHeightPx, 1.08);
      }
      continue;
    }

    const last = unit[unit.length - 1];
    if (last.tagName === "TABLE") {
      placeOversizedTable(
        unit.slice(0, -1),
        last as HTMLTableElement,
        pages,
        createNextPage,
        targetHeightPx,
      );
      continue;
    }

    for (const el of unit) {
      let cur = pages[pages.length - 1];
      if (!hasVisibleContent(cur.article) && isEmptySpacer(el)) continue;
      cur.article.appendChild(el);
      if (!fitsWithinPage(cur.section, targetHeightPx)) {
        el.remove();
        if (hasVisibleContent(cur.article)) {
          cur = createNextPage();
          if (isEmptySpacer(el)) continue;
        }
        cur.article.appendChild(el);
      }
    }
  }

  while (pages.length > 1 && !hasVisibleContent(pages[pages.length - 1].article)) {
    const empty = pages.pop()!;
    empty.section.remove();
  }

  // If a trailing page only holds a small spillover before the next Word page break,
  // pull it onto the previous page when compact spacing fits cleanly.
  if (options.fitWordPages && pages.length >= 2) {
    const last = pages[pages.length - 1];
    const prev = pages[pages.length - 2];
    const lastH = last.article.getBoundingClientRect().height;
    if (lastH > 0 && lastH <= targetHeightPx * 0.24) {
      const moved = Array.from(last.article.children) as HTMLElement[];
      for (const el of moved) prev.article.appendChild(el);
      if (compactContainerToFit(prev.section, prev.article, targetHeightPx, 1.14)) {
        pages.pop();
        last.section.remove();
      } else {
        for (const el of moved) last.article.appendChild(el);
      }
    }
  }

  const lockedHeight = section.style.minHeight || `${targetHeightPx}px`;
  for (const p of pages) {
    p.section.style.height = lockedHeight;
  }

  section.remove();
  return pages.map((p) => p.section);
}

function hasRealSectionContent(section: HTMLElement): boolean {
  const articles = Array.from(section.querySelectorAll(":scope > article")) as HTMLElement[];
  for (const art of articles) {
    for (const child of Array.from(art.children)) {
      if (child.classList.contains("gk-docx-divider")) continue;
      if (!isEmptySpacer(child)) return true;
    }
  }
  return false;
}

/**
 * Split any overflowing <section class="docx"> inside `container` into exact
 * page-sized sections so Preview, Download PDF, and Print match 1-to-1.
 */
export function paginateDocx(
  container: HTMLElement,
  options: PaginateOptions = {},
): { pageCount: number } {
  const wrapper =
    (container.querySelector(".docx-wrapper") as HTMLElement | null) || container;
  const rawSections = Array.from(
    wrapper.querySelectorAll(":scope > section.docx"),
  ) as HTMLElement[];

  // Drop phantom blank sections produced by redundant page-break splits
  // (e.g. an empty <p> + stray divider with zero text/tables/media).
  const originalSections: HTMLElement[] = [];
  for (const s of rawSections) {
    if (rawSections.length > 1 && !hasRealSectionContent(s)) {
      s.remove();
    } else {
      originalSections.push(s);
    }
  }
  if (originalSections.length === 0 && rawSections.length > 0) {
    wrapper.appendChild(rawSections[0]);
    originalSections.push(rawSections[0]);
  }

  // Find default non-empty header/footer from sibling sections in case section 0
  // has an empty first-page header/footer (<w:titlePg/>) and overflows to page 2+.
  let fallbackContHeader: HTMLElement | null = null;
  let fallbackContFooter: HTMLElement | null = null;
  for (const s of originalSections) {
    if (!fallbackContHeader) {
      const h = s.querySelector(":scope > header") as HTMLElement | null;
      if (h && (h.textContent || "").trim()) fallbackContHeader = h;
    }
    if (!fallbackContFooter) {
      const f = s.querySelector(":scope > footer") as HTMLElement | null;
      if (f && (f.textContent || "").trim()) fallbackContFooter = f;
    }
  }

  const finalSections: HTMLElement[] = [];
  for (const sec of originalSections) {
    const produced = paginateSingleSection(
      wrapper,
      sec,
      options,
      fallbackContHeader,
      fallbackContFooter,
    );
    finalSections.push(...produced);
  }

  const totalPages = finalSections.length;
  finalSections.forEach((sec, idx) => {
    const pageNum = String(idx + 1);
    const numPages = String(totalPages);
    sec.querySelectorAll('[data-gk-field="PAGE"]').forEach((el) => {
      el.textContent = pageNum;
    });
    sec.querySelectorAll('[data-gk-field="NUMPAGES"]').forEach((el) => {
      el.textContent = numPages;
    });
  });

  return { pageCount: totalPages };
}
