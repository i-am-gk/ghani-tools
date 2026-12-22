"use client";

import { useEffect, useRef, useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2, Printer } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import {
  fixRenderedDocx,
  hasLastRenderedPageBreaks,
  preprocessDocxBuffer,
} from "@/lib/docx-preview-fix";
import { paginateDocx } from "@/lib/docx-paginate";
import { addInvisibleTextLayer } from "@/lib/pdf-text-layer";

const PRINT_STYLE_ID = "gk-docx-print-pages";

function sectionDimensionsPt(section: HTMLElement): { width: number; height: number } {
  const w = parseFloat(section.style.width);
  const h = parseFloat(section.style.height || section.style.minHeight);
  if (Number.isFinite(w) && w > 0 && Number.isFinite(h) && h > 0) {
    return { width: w, height: h };
  }
  const rect = section.getBoundingClientRect();
  return {
    width: rect.width > 0 ? rect.width * 0.75 : 612,
    height: rect.height > 0 ? rect.height * 0.75 : 792,
  };
}

function updatePrintPageStyles(container: HTMLElement) {
  let styleEl = document.getElementById(PRINT_STYLE_ID) as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement("style");
    styleEl.id = PRINT_STYLE_ID;
    document.head.appendChild(styleEl);
  }
  const sections = Array.from(container.querySelectorAll("section.docx")) as HTMLElement[];
  if (sections.length === 0) {
    styleEl.textContent = "";
    return;
  }

  const pageRules = new Map<string, string>();
  const cssLines: string[] = [];
  sections.forEach((sec) => {
    const { width, height } = sectionDimensionsPt(sec);
    const key = `${width.toFixed(2)}x${height.toFixed(2)}`;
    let pageName = pageRules.get(key);
    if (!pageName) {
      pageName = `gk-doc-page-${pageRules.size}`;
      pageRules.set(key, pageName);
      cssLines.push(
        `@page ${pageName} { size: ${width.toFixed(2)}pt ${height.toFixed(2)}pt; margin: 0; }`,
      );
    }
    sec.style.page = pageName;
  });

  const first = sectionDimensionsPt(sections[0]);
  styleEl.textContent = `
    @page { size: ${first.width.toFixed(2)}pt ${first.height.toFixed(2)}pt; margin: 0; }
    ${cssLines.join("\n")}
  `;
}

export default function WordToPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [ready, setReady] = useState(false);
  const [busy, setBusy] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [done, setDone] = useState(false);
  const [printNote, setPrintNote] = useState(false);
  const [fallbackUsed, setFallbackUsed] = useState(false);
  const [error, setError] = useState("");
  const previewRef = useRef<HTMLDivElement>(null);
  const pendingRef = useRef<{ buffer: ArrayBuffer; name: string } | null>(null);

  useEffect(() => {
    return () => {
      document.getElementById(PRINT_STYLE_ID)?.remove();
    };
  }, []);

  async function convert(f: File) {
    setError("");
    setDone(false);
    setPrintNote(false);
    setReady(false);
    setPageCount(0);
    setFallbackUsed(false);
    setBusy(true);
    try {
      const rawBuffer = await f.arrayBuffer();
      const container = previewRef.current;
      if (!container) throw new Error("Preview is not ready.");
      container.innerHTML = "";

      const arrayBuffer = await preprocessDocxBuffer(rawBuffer);
      const hasWordBreaks = await hasLastRenderedPageBreaks(arrayBuffer);
      const { renderAsync } = await import("docx-preview");
      await renderAsync(arrayBuffer, container, undefined, {
        className: "docx",
        inWrapper: true,
        hideWrapperOnPrint: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        ignoreLastRenderedPageBreak: !hasWordBreaks,
        renderHeaders: true,
        renderFooters: true,
        useBase64URL: true,
      });

      if (document.fonts?.ready) {
        await document.fonts.ready;
      }

      try {
        await fixRenderedDocx(container, arrayBuffer);
      } catch (fixError) {
        console.warn("GK: document fix-up failed, using raw render.", fixError);
      }

      let pages = container.querySelectorAll("section.docx").length;
      try {
        pages = paginateDocx(container, { fitWordPages: hasWordBreaks }).pageCount;
      } catch (paginateError) {
        console.warn("GK: DOM pagination failed, keeping unsplit sections.", paginateError);
      }

      updatePrintPageStyles(container);
      pendingRef.current = { buffer: arrayBuffer, name: f.name };
      setFile(f);
      setPageCount(pages);
      setReady(true);
    } catch (e) {
      console.error(e);
      try {
        const arrayBuffer = await f.arrayBuffer();
        await convertPlainText(arrayBuffer, f.name);
        if (previewRef.current) previewRef.current.innerHTML = "";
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

  /**
   * Download PDF directly from the paginated 1-page <section> elements,
   * combining crisp lossless visual capture with an invisible selectable text
   * layer and clickable hyperlinks.
   */
  async function downloadPdf() {
    const container = previewRef.current;
    const pending = pendingRef.current;
    if (!container || !pending) return;
    setError("");
    setDone(false);
    setPrintNote(false);
    setDownloading(true);
    try {
      const sections = Array.from(container.querySelectorAll("section.docx")) as HTMLElement[];
      if (sections.length === 0) throw new Error("Nothing rendered to download.");

      const html2canvas = (await import("html2canvas")).default;
      let pdf: jsPDF | null = null;

      // Tailwind preflight sets `img { display: block; height: auto }` and
      // `html { line-height: 1.5 }`, which breaks html2canvas's FontMetrics
      // baseline probe (a temporary `body > div` containing a `<span>` and 1x1 `<img>`)
      // and shifts every rendered line of text 3-4px downward inside table cells,
      // headers, and callout boxes. Reset line-height and img display on that probe.
      const h2cFixStyle = document.createElement("style");
      h2cFixStyle.id = "gk-h2c-baseline-fix";
      h2cFixStyle.textContent = `
        body > div:has(> img[width="1"][height="1"]) { line-height: 1 !important; }
        body > div > img[width="1"][height="1"] { display: inline-block !important; width: 1px !important; height: 1px !important; }
      `;
      document.head.appendChild(h2cFixStyle);

      try {
        for (let i = 0; i < sections.length; i++) {
          const section = sections[i];
          const { width: pageWidth, height: pageHeight } = sectionDimensionsPt(section);
          const orientation = pageWidth > pageHeight ? "l" : "p";

          if (!pdf) {
            pdf = new jsPDF({
              orientation,
              unit: "pt",
              format: [pageWidth, pageHeight],
              compress: true,
            });
          } else {
            pdf.addPage([pageWidth, pageHeight], orientation);
          }

          const prevShadow = section.style.boxShadow;
          section.style.boxShadow = "none";

          let canvas: HTMLCanvasElement;
          try {
            canvas = await html2canvas(section, {
              scale: 2.5,
              useCORS: true,
              backgroundColor: "#ffffff",
              logging: false,
            });
          } finally {
            section.style.boxShadow = prevShadow;
          }

          pdf.addImage(
            canvas.toDataURL("image/png"),
            "PNG",
            0,
            0,
            pageWidth,
            pageHeight,
            undefined,
            "FAST",
          );

          try {
            addInvisibleTextLayer(pdf, section, pageWidth, pageHeight);
          } catch (textLayerErr) {
            console.warn("GK: could not embed selectable text layer on page", i + 1, textLayerErr);
          }
        }
      } finally {
        h2cFixStyle.remove();
      }

      if (!pdf) throw new Error("Could not generate PDF.");
      downloadBlob(pdf.output("blob"), `${baseName(pending.name)}.pdf`);
      setDone(true);
    } catch (e) {
      console.error(e);
      setError(
        "Sorry, the PDF could not be made from this render. Try “Print / Save as PDF” instead — it uses the browser directly.",
      );
    } finally {
      setDownloading(false);
    }
  }

  function printPdf() {
    setDone(false);
    setPrintNote(true);
    window.print();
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
    const pdf = new jsPDF({ unit: "pt", format: "a4", compress: true });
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
      description="Upload a .docx Word document. It renders with its real colours, fonts, tables, headers and page breaks — and downloads as a crisp, searchable PDF."
    >
      <Dropzone
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        hint="Accepted: .docx Word documents"
        onFiles={(files) => {
          convert(files[0]);
        }}
      />
      {busy && (
        <p className="gk-no-print mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading and paginating your document…
        </p>
      )}
      {ready && (
        <div className="gk-no-print mt-6 flex flex-col gap-3 sm:flex-row sm:items-center">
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
            <Printer className="w-5 h-5" /> Print / Save as PDF (vector)
          </button>
          {pageCount > 0 && (
            <span className="text-sm font-medium text-stone-500">
              {pageCount} page{pageCount > 1 ? "s" : ""} ready
            </span>
          )}
        </div>
      )}
      {ready && (
        <p className="gk-no-print mt-3 text-sm text-stone-600">
          “Download PDF” saves your paginated document with selectable text and links. You can also use
          “Print / Save as PDF” (with “Background graphics” enabled) for pure browser vector output.
        </p>
      )}
      {done && file && (
        <p className="gk-no-print mt-6 flex items-center gap-2 rounded-xl bg-green-50 border border-green-200 text-green-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF ({baseName(file.name)}.pdf) has been downloaded.
        </p>
      )}
      {printNote && (
        <p className="gk-no-print mt-6 flex items-center gap-2 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 px-4 py-3 text-sm">
          <Printer className="w-4 h-4 shrink-0" /> Print dialog opened — choose “Save as PDF” and turn on “Background graphics” to keep colours and shading.
        </p>
      )}
      {fallbackUsed && (
        <p className="gk-no-print mt-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 px-4 py-3 text-sm">
          Note: the full layout could not be rendered for this file, so a simple text version was used instead — the words are all there, but tables and code layout may look simpler.
        </p>
      )}
      {error && (
        <p className="gk-no-print mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
      <div className="gk-print-area-wrap mt-8">
        {ready && (
          <p className="gk-no-print text-sm font-semibold text-stone-700 mb-2">
            Preview — exact page layout ({pageCount} page{pageCount > 1 ? "s" : ""}):
          </p>
        )}
        <div id="gk-print-doc" ref={previewRef} className="docx-preview-area" />
      </div>
    </ToolLayout>
  );
}
