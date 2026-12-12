"use client";

import { useRef, useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2, Printer } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import { fixRenderedDocx } from "@/lib/docx-preview-fix";

/**
 * Word to PDF — faithful version.
 *
 * The old versions used mammoth, which strips ALL Word styling — run
 * colours, table shading, fonts, borders, underlines. It then invented
 * its own black-on-white / warm-beige look, so a navy header became
 * black text on white and code/UML tables lost their shape.
 *
 * This version uses docx-preview (docxjs): it parses document.xml +
 * styles.xml and renders the document with its REAL colours, fonts,
 * shading, borders, tables and page size (e.g. this test file is US
 * Letter, 612 x 792 pt, margins 54pt / 57.6pt — exactly what Word uses).
 * No GK colours are applied inside the document preview at all.
 *
 * Two ways to get the PDF, both from the same faithful render:
 *  1. "Download PDF" — html2canvas photographs the rendered pages
 *     into a PDF. Looks exactly right, but it is an image PDF
 *     (text is not selectable).
 *  2. "Print / Save as PDF" — window.print() with print CSS that hides
 *     the GK header/buttons and shows only the document at its real
 *     page size. The browser's "Save as PDF" then makes a VECTOR,
 *     selectable-text PDF with the exact colours. This is the best
 *     route for "exactly the same".
 *
 * After rendering, fixRenderedDocx (lib/docx-preview-fix.ts) repairs
 * three docx-preview behaviours that break exactness, all confirmed
 * against the Java-notes test file on 11 Dec 2026:
 *  - paragraph bottom borders (heading underlines) become real divider
 *    divs, because html2canvas draws border-bottom through the text;
 *  - body spans get the document's Normal-style font (Calibri) instead
 *    of the theme's Cambria serif that docx-preview defaults them to;
 *  - monospace code/UML spans get white-space: pre + non-breaking
 *    spaces so ASCII diagrams cannot wrap or collapse out of alignment.
 * The fixes run once, right after renderAsync, so the preview, the
 * Download PDF and the Print path all use the same fixed DOM.
 *
 * mammoth plain-text is kept ONLY as a last-resort fallback if
 * docx-preview fails to render a file.
 */
export default function WordToPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [ready, setReady] = useState(false);
  const [busy, setBusy] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [done, setDone] = useState(false);
  const [fallbackUsed, setFallbackUsed] = useState(false);
  const [error, setError] = useState("");
  const previewRef = useRef<HTMLDivElement>(null);
  const pendingRef = useRef<{ buffer: ArrayBuffer; name: string } | null>(null);

  async function convert(f: File) {
    setError("");
    setDone(false);
    setReady(false);
    setFallbackUsed(false);
    setBusy(true);
    try {
      const arrayBuffer = await f.arrayBuffer();
      const container = previewRef.current;
      if (!container) throw new Error("Preview is not ready.");
      container.innerHTML = "";
      const { renderAsync } = await import("docx-preview");
      await renderAsync(arrayBuffer, container, undefined, {
        className: "docx",
        inWrapper: true,
        hideWrapperOnPrint: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
      });
      // Repair the three known docx-preview fidelity gaps (borders,
      // body font, monospace wrapping) before showing or printing.
      // A failure here must never break the conversion itself.
      try {
        await fixRenderedDocx(container, arrayBuffer);
      } catch (fixError) {
        console.warn("GK: document fix-up failed, using the raw render.", fixError);
      }
      pendingRef.current = { buffer: arrayBuffer, name: f.name };
      setFile(f);
      setReady(true);
    } catch (e) {
      console.error(e);
      // Last resort: simple text version, and say so honestly.
      try {
        const arrayBuffer = await f.arrayBuffer();
        await convertPlainText(arrayBuffer, f.name);
        pendingRef.current = null;
        setFallbackUsed(true);
        setFile(f);
        setDone(true);
      } catch (fallbackError) {
        console.error(fallbackError);
        setError("Sorry, this Word file could not be converted. Please try a normal .docx file.");
      }
    } finally {
      setBusy(false);
    }
  }

  /** Read the document's own page size (pt) from the first rendered section. */
  function pageSizePt(): { width: number; height: number } {
    const section = previewRef.current?.querySelector("section.docx") as HTMLElement | null;
    const w = section ? parseFloat(section.style.width) : NaN;
    const h = section ? parseFloat(section.style.minHeight) : NaN;
    return {
      width: Number.isFinite(w) && w > 0 ? w : 612,
      height: Number.isFinite(h) && h > 0 ? h : 792,
    };
  }

  /**
   * Option 1: photograph the faithful render into an image PDF.
   *
   * Heading divider lines (.gk-docx-divider, from lib/docx-preview-fix.ts)
   * are drawn MANUALLY onto the canvas, not left for html2canvas:
   * html2canvas lays the page out itself and places those 1.25pt divider
   * divs at the wrong height — straight through the heading text, exactly
   * like it did with the original paragraph bottom border. The real
   * browser's geometry (getBoundingClientRect) is correct, so the divs are
   * hidden before photographing and their lines are painted onto the canvas
   * at their true positions afterwards. Preview and Print keep the divs:
   * both use the real browser layout and show them correctly.
   */
  async function downloadPdf() {
    const container = previewRef.current;
    const pending = pendingRef.current;
    if (!container || !pending) return;
    setError("");
    setDownloading(true);
    try {
      const sections = Array.from(container.querySelectorAll("section.docx")) as HTMLElement[];
      if (sections.length === 0) throw new Error("Nothing rendered to download.");
      const { width: pageWidth, height: pageHeight } = pageSizePt();
      const html2canvas = (await import("html2canvas")).default;
      const pdf = new jsPDF({ unit: "pt", format: [pageWidth, pageHeight] });
      let firstPage = true;
      for (const section of sections) {
        // The library's page shadow must not be photographed into the PDF.
        const prevShadow = section.style.boxShadow;
        section.style.boxShadow = "none";
        // Measure the heading dividers with the real browser layout, then
        // hide them so html2canvas cannot draw them in the wrong place.
        const sectionRect = section.getBoundingClientRect();
        const dividers = Array.from(section.querySelectorAll(".gk-docx-divider")) as HTMLElement[];
        const dividerLines = dividers.map((div) => {
          const r = div.getBoundingClientRect();
          return {
            x: r.left - sectionRect.left,
            y: r.top - sectionRect.top,
            w: r.width,
            h: r.height,
            color: window.getComputedStyle(div).backgroundColor || "#1B365D",
            prevDisplay: div.style.display,
          };
        });
        dividers.forEach((div) => {
          div.style.display = "none";
        });
        // Measure the document header (if any) and the page margins, so
        // continuation pages can repeat the header like Word does instead
        // of starting mid-sentence at the very top edge.
        const headerEl = section.querySelector("header");
        const headerText = headerEl ? (headerEl.textContent || "").trim() : "";
        const headerBottomCss =
          headerEl && headerText
            ? headerEl.getBoundingClientRect().bottom - sectionRect.top
            : 0;
        const sectionStyle = window.getComputedStyle(section);
        const topPaddingCss = parseFloat(sectionStyle.paddingTop) || 0;
        const bottomPaddingCss = parseFloat(sectionStyle.paddingBottom) || 0;
        let canvas: HTMLCanvasElement;
        try {
          canvas = await html2canvas(section, {
            scale: 2,
            useCORS: true,
            backgroundColor: "#ffffff",
            logging: false,
          });
        } finally {
          section.style.boxShadow = prevShadow;
          dividers.forEach((div, i) => {
            div.style.display = dividerLines[i].prevDisplay;
          });
        }
        // Paint each divider line onto the canvas at its true position.
        if (dividerLines.length > 0) {
          const ctx = canvas.getContext("2d");
          if (ctx) {
            const scale = canvas.width / sectionRect.width;
            for (const line of dividerLines) {
              ctx.fillStyle = line.color;
              ctx.fillRect(line.x * scale, line.y * scale, line.w * scale, Math.max(line.h * scale, 1));
            }
          }
        }
        // A section can be taller than one page (docx-preview only splits
        // at explicit page breaks), so slice it into pages. The cut must
        // fall BETWEEN lines, never through them: slicing at the exact
        // page height cuts text lines in half (the top half on one page,
        // the bottom half on the next). Instead, search upward from the
        // ideal page bottom for the row with the least ink — a gap between
        // lines — and cut there, like Word's pagination. Continuation
        // pages also repeat the document header and keep top/bottom
        // margins, so text never starts or ends at the page edge.
        const pageHeightPx = Math.floor((canvas.width * pageHeight) / pageWidth);
        const canvasScale = canvas.width / sectionRect.width;
        const headerStripPx = Math.round(headerBottomCss * canvasScale);
        const topReservePx =
          headerStripPx > 0
            ? headerStripPx + Math.round(6 * canvasScale)
            : Math.round(topPaddingCss * canvasScale);
        const bottomReservePx = Math.round(bottomPaddingCss * canvasScale);
        const canvasCtx = canvas.getContext("2d");

        // Find the best cut row at or above maxY: the row with the fewest
        // dark pixels (a gap between text lines). Ties go to the lowest
        // row, so the page stays as full as possible.
        function findCutY(startY: number, maxY: number): number {
          if (maxY >= canvas.height) return canvas.height;
          const searchWindow = Math.floor(pageHeightPx * 0.12);
          const searchTop = Math.max(startY + Math.floor(pageHeightPx * 0.5), maxY - searchWindow);
          if (!canvasCtx || searchTop >= maxY) return maxY;
          const band = canvasCtx.getImageData(0, searchTop, canvas.width, maxY - searchTop);
          const data = band.data;
          const rowStride = canvas.width * 4;
          let bestY = maxY;
          let bestInk = Infinity;
          for (let row = 0; row < maxY - searchTop; row++) {
            let ink = 0;
            const rowStart = row * rowStride;
            for (let x = 0; x < canvas.width; x += 3) {
              const i = rowStart + x * 4;
              // Dark pixel? (text/borders are dark; page and code-table
              // backgrounds are near-white and do not count)
              if (data[i] * 0.299 + data[i + 1] * 0.587 + data[i + 2] * 0.114 < 180) ink++;
            }
            if (ink <= bestInk) {
              bestInk = ink;
              bestY = searchTop + row;
            }
          }
          return bestY;
        }

        let rendered = 0;
        let firstSliceOfSection = true;
        while (rendered < canvas.height) {
          const reserveTop = firstSliceOfSection ? 0 : topReservePx;
          const usableHeight = pageHeightPx - reserveTop - bottomReservePx;
          const cutY = findCutY(rendered, rendered + usableHeight);
          const sliceHeight = cutY - rendered;
          if (sliceHeight <= 0) break;
          const pageCanvas = document.createElement("canvas");
          pageCanvas.width = canvas.width;
          pageCanvas.height = pageHeightPx;
          const ctx = pageCanvas.getContext("2d");
          if (!ctx) throw new Error("Could not draw the page image.");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, pageCanvas.width, pageCanvas.height);
          if (!firstSliceOfSection && headerStripPx > 0) {
            // Repeat the document header at the top, like Word.
            ctx.drawImage(canvas, 0, 0, canvas.width, headerStripPx, 0, 0, canvas.width, headerStripPx);
          }
          ctx.drawImage(canvas, 0, rendered, canvas.width, sliceHeight, 0, reserveTop, canvas.width, sliceHeight);
          if (!firstPage) pdf.addPage([pageWidth, pageHeight]);
          firstPage = false;
          pdf.addImage(pageCanvas.toDataURL("image/jpeg", 0.92), "JPEG", 0, 0, pageWidth, pageHeight);
          rendered = cutY;
          firstSliceOfSection = false;
        }
      }
      downloadBlob(pdf.output("blob"), `${baseName(pending.name)}.pdf`);
      setDone(true);
    } catch (e) {
      console.error(e);
      setError("Sorry, the PDF could not be made from this render. Try “Print / Save as PDF” instead — it uses the browser and usually works.");
    } finally {
      setDownloading(false);
    }
  }

  /** Option 2: browser print → Save as PDF (vector, selectable text). */
  function printPdf() {
    window.print();
    setDone(true);
  }

  async function convertPlainText(arrayBuffer: ArrayBuffer, name: string) {
    const mammoth = await import("mammoth");
    const { value: htmlText } = await mammoth.convertToHtml({ arrayBuffer });
    const parser = new DOMParser();
    const docEl = parser.parseFromString(htmlText, "text/html");
    type Block = { tag: string; text: string };
    const blocks: Block[] = [];
    docEl.body.querySelectorAll("h1, h2, h3, h4, p, li").forEach((el) => {
      const text = (el.textContent || "").trim();
      if (text) blocks.push({ tag: el.tagName.toLowerCase(), text });
    });
    if (blocks.length === 0) {
      const raw = (await mammoth.extractRawText({ arrayBuffer })).value;
      raw.split(/\n+/).forEach((t) => {
        const text = t.trim();
        if (text) blocks.push({ tag: "p", text });
      });
    }
    if (blocks.length === 0) throw new Error("No readable text found in this Word file.");
    const pdf = new jsPDF({ unit: "pt", format: "a4" });
    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const margin = 56;
    const maxWidth = pageWidth - margin * 2;
    let y = margin;
    for (const block of blocks) {
      const isHeading = block.tag.startsWith("h");
      const size = block.tag === "h1" ? 20 : block.tag === "h2" ? 16 : block.tag === "h3" ? 13 : 11;
      pdf.setFont("helvetica", isHeading ? "bold" : "normal");
      pdf.setFontSize(size);
      const lines = pdf.splitTextToSize(block.text, maxWidth);
      const lineHeight = size * 1.5;
      for (const line of lines) {
        if (y + lineHeight > pageHeight - margin) {
          pdf.addPage();
          y = margin;
        }
        pdf.text(line, margin, y);
        y += lineHeight;
      }
      y += isHeading ? 8 : 4;
    }
    downloadBlob(pdf.output("blob"), `${baseName(name)}.pdf`);
  }

  return (
    <ToolLayout
      title="Word to PDF"
      description="Upload a .docx Word document. It renders with its real colours, fonts, tables and layout — exactly as in Word — and you can download it or print it as a PDF."
    >
      <Dropzone
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        hint="Accepted: .docx Word documents"
        onFiles={(files) => {
          convert(files[0]);
        }}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading your document…
        </p>
      )}
      {ready && (
        <div className="mt-6 flex flex-col gap-3 sm:flex-row">
          <button
            type="button"
            onClick={downloadPdf}
            disabled={downloading}
            className="inline-flex items-center justify-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
          >
            {downloading ? <Loader2 className="w-5 h-5 animate-spin" /> : <Download className="w-5 h-5" />}
            {downloading ? "Making your PDF…" : "Download PDF"}
          </button>
          <button
            type="button"
            onClick={printPdf}
            className="inline-flex items-center justify-center gap-2 rounded-xl border border-stone-300 bg-white px-5 py-3 font-semibold text-stone-800 shadow-sm hover:border-orange-400 hover:text-orange-700"
          >
            <Printer className="w-5 h-5" /> Print / Save as PDF (best quality)
          </button>
        </div>
      )}
      {ready && (
        <p className="mt-3 text-sm text-stone-600">
          Best quality: use “Print / Save as PDF”, then in the print window choose “Save as PDF” and turn on
          “Background graphics” — that PDF keeps the exact colours and its text stays selectable. “Download PDF”
          looks the same but is a picture of the pages, so its text cannot be selected.
        </p>
      )}
      {done && file && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-green-50 border border-green-200 text-green-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF ({baseName(file.name)}.pdf) has been downloaded.
        </p>
      )}
      {fallbackUsed && (
        <p className="mt-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 px-4 py-3 text-sm">
          Note: the full layout could not be rendered for this file, so a simple text version was used instead — the words are all there, but tables and code layout may look simpler.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
      <div className="mt-8">
        {ready && <p className="text-sm font-semibold text-stone-700 mb-2">Preview — this is how your PDF will look:</p>}
        {/* The rendered document lives here. id="gk-print-doc" is what the
            print CSS shows (and the only thing it shows) when printing. */}
        <div id="gk-print-doc" ref={previewRef} className="docx-preview-area" />
      </div>
    </ToolLayout>
  );
}
