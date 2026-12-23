"use client";

import { useEffect, useRef, useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2, Printer } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import { renderWorkbookToContainer } from "@/lib/xlsx-render";
import { addInvisibleTextLayer } from "@/lib/pdf-text-layer";

const PRINT_STYLE_ID = "gk-xlsx-print-pages";

function sectionDimensionsPt(section: HTMLElement): { width: number; height: number } {
  const w = parseFloat(section.style.width);
  const h = parseFloat(section.style.height || section.style.minHeight);
  if (Number.isFinite(w) && w > 0 && Number.isFinite(h) && h > 0) {
    return { width: w, height: h };
  }
  const rect = section.getBoundingClientRect();
  return {
    width: rect.width > 0 ? rect.width * 0.75 : 841.89,
    height: rect.height > 0 ? rect.height * 0.75 : 595.28,
  };
}

function updatePrintPageStyles(container: HTMLElement) {
  let styleEl = document.getElementById(PRINT_STYLE_ID) as HTMLStyleElement | null;
  if (!styleEl) {
    styleEl = document.createElement("style");
    styleEl.id = PRINT_STYLE_ID;
    document.head.appendChild(styleEl);
  }
  const sections = Array.from(container.querySelectorAll("section.xlsx-page")) as HTMLElement[];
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
      pageName = `gk-xlsx-page-${pageRules.size}`;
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

export default function ExcelToPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [sheetCount, setSheetCount] = useState(0);
  const [pageCount, setPageCount] = useState(0);
  const [ready, setReady] = useState(false);
  const [busy, setBusy] = useState(false);
  const [downloading, setDownloading] = useState(false);
  const [done, setDone] = useState(false);
  const [printNote, setPrintNote] = useState(false);
  const [error, setError] = useState("");
  const previewRef = useRef<HTMLDivElement>(null);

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
    setSheetCount(0);
    setPageCount(0);
    setBusy(true);
    try {
      const container = previewRef.current;
      if (!container) throw new Error("Preview is not ready.");
      const arrayBuffer = await f.arrayBuffer();

      if (document.fonts?.ready) {
        await document.fonts.ready;
      }

      const info = await renderWorkbookToContainer(arrayBuffer, f.name, container);
      updatePrintPageStyles(container);
      setFile(f);
      setSheetCount(info.sheetCount);
      setPageCount(info.pageCount);
      setReady(true);
    } catch (e) {
      console.error(e);
      if (previewRef.current) previewRef.current.innerHTML = "";
      setError(
        e instanceof Error && e.message.toLowerCase().includes("empty")
          ? "This spreadsheet looks empty."
          : "Sorry, this spreadsheet could not be converted. Please try a normal .xlsx, .xls or .csv file.",
      );
    } finally {
      setBusy(false);
    }
  }

  async function downloadPdf() {
    const container = previewRef.current;
    if (!container || !file) return;
    setError("");
    setDone(false);
    setPrintNote(false);
    setDownloading(true);
    try {
      const sections = Array.from(container.querySelectorAll("section.xlsx-page")) as HTMLElement[];
      if (sections.length === 0) throw new Error("Nothing rendered to download.");

      const html2canvas = (await import("html2canvas")).default;
      let pdf: jsPDF | null = null;

      // Reset Tailwind preflight's `line-height: 1.5` and `img { display: block; height: auto }`
      // on html2canvas's FontMetrics baseline probe so cell text stays perfectly centered.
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
            console.warn("GK: could not embed selectable text layer on sheet page", i + 1, textLayerErr);
          }
        }
      } finally {
        h2cFixStyle.remove();
      }

      if (!pdf) throw new Error("Could not generate PDF.");
      downloadBlob(pdf.output("blob"), `${baseName(file.name)}.pdf`);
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

  return (
    <ToolLayout
      title="Excel to PDF"
      description="Upload an Excel (.xlsx, .xls) or CSV file. Preserves real cell colours, merged cells, borders, fonts, column widths, charts and page setup."
    >
      <Dropzone
        accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        hint="Accepted: .xlsx, .xls, .csv"
        onFiles={(files) => convert(files[0])}
      />
      {busy && (
        <p className="gk-no-print mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading sheets, styles and layout…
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
              {sheetCount} sheet{sheetCount > 1 ? "s" : ""} · {pageCount} page{pageCount > 1 ? "s" : ""} ready
            </span>
          )}
        </div>
      )}
      {ready && (
        <p className="gk-no-print mt-3 text-sm text-stone-600">
          “Download PDF” saves your exact formatted sheets with selectable text. You can also use “Print / Save as PDF”
          (with “Background graphics” enabled) for pure browser vector output.
        </p>
      )}
      {done && file && (
        <p className="gk-no-print mt-6 flex items-center gap-2 rounded-xl bg-green-50 border border-green-200 text-green-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF ({baseName(file.name)}.pdf) has been downloaded.
        </p>
      )}
      {printNote && (
        <p className="gk-no-print mt-6 flex items-center gap-2 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 px-4 py-3 text-sm">
          <Printer className="w-4 h-4 shrink-0" /> Print dialog opened — choose “Save as PDF” and turn on “Background graphics” to keep cell shading and borders.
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
        <div id="gk-print-doc" ref={previewRef} className="xlsx-preview-area" />
      </div>
    </ToolLayout>
  );
}
