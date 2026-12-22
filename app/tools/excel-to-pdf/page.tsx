"use client";

import { useState } from "react";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";

type SheetData = {
  name: string;
  head: string[][];
  body: string[][];
  cols: number;
  rows: number;
};

export default function ExcelToPdfPage() {
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; sheets: number; rows: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(null);
    setBusy(true);
    try {
      const XLSX = await import("xlsx");
      const data = await f.arrayBuffer();
      const wb = XLSX.read(data, { type: "array", cellDates: true });
      if (wb.SheetNames.length === 0) throw new Error("No sheet found in this file.");

      const sheets: SheetData[] = [];
      for (const sheetName of wb.SheetNames) {
        const ws = wb.Sheets[sheetName];
        if (!ws) continue;
        const rows = XLSX.utils.sheet_to_json<unknown[]>(ws, {
          header: 1,
          defval: "",
          raw: false,
        });
        const clean = rows.filter((r) =>
          Array.isArray(r) && r.some((c) => c !== null && c !== undefined && String(c).trim() !== ""),
        );
        if (clean.length === 0) continue;

        const maxCols = clean.reduce((m, r) => Math.max(m, r.length), 0);
        if (maxCols === 0) continue;

        const normalized = clean.map((r) =>
          Array.from({ length: maxCols }, (_, i) => String(r[i] ?? "").trim()),
        );
        sheets.push({
          name: sheetName,
          head: [normalized[0]],
          body: normalized.slice(1),
          cols: maxCols,
          rows: normalized.length,
        });
      }

      if (sheets.length === 0) throw new Error("This spreadsheet looks empty.");

      const pickPage = (cols: number): { orientation: "p" | "l"; format: "a4" | "a3" } => {
        if (cols > 11) return { orientation: "l", format: "a3" };
        if (cols > 4) return { orientation: "l", format: "a4" };
        return { orientation: "p", format: "a4" };
      };

      const firstPage = pickPage(sheets[0].cols);
      const pdf = new jsPDF({
        orientation: firstPage.orientation,
        unit: "pt",
        format: firstPage.format,
        compress: true,
      });

      sheets.forEach((sheet, idx) => {
        const cfg = pickPage(sheet.cols);
        if (idx > 0) {
          pdf.addPage(cfg.format, cfg.orientation);
        }

        let startY = 36;
        if (sheets.length > 1) {
          pdf.setFont("helvetica", "bold");
          pdf.setFontSize(12);
          pdf.setTextColor(28, 25, 23);
          pdf.text(sheet.name, 36, startY);
          startY += 14;
        }

        autoTable(pdf, {
          head: sheet.head,
          body: sheet.body,
          startY,
          margin: { top: 36, right: 32, bottom: 36, left: 32 },
          styles: {
            fontSize: sheet.cols > 8 ? 8 : 9,
            cellPadding: sheet.cols > 8 ? 4 : 5,
            overflow: "linebreak",
          },
          headStyles: { fillColor: [234, 88, 12], textColor: [255, 255, 255] },
          alternateRowStyles: { fillColor: [250, 247, 242] },
          horizontalPageBreak: sheet.cols > 12,
        });
      });

      const blob = pdf.output("blob");
      const outName = `${baseName(f.name)}.pdf`;
      downloadBlob(blob, outName);
      setDone({
        name: outName,
        sheets: sheets.length,
        rows: sheets.reduce((sum, s) => sum + s.rows, 0),
        blob,
      });
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.includes("empty")
          ? "This spreadsheet looks empty."
          : "Sorry, this spreadsheet could not be converted. Please try a normal .xlsx, .xls or .csv file.",
      );
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="Excel to PDF"
      description="Upload an Excel (.xlsx, .xls) or CSV file and download it as a formatted PDF table. All non-empty sheets are included."
    >
      <Dropzone
        accept=".xlsx,.xls,.csv,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
        hint="Accepted: .xlsx, .xls, .csv"
        onFiles={(files) => convert(files[0])}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Converting your spreadsheet…
        </p>
      )}
      {done && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <span className="flex items-center gap-2">
            <Download className="w-5 h-5 shrink-0" />
            Done! Converted {done.sheets} sheet{done.sheets > 1 ? "s" : ""} ({done.rows} rows) into{" "}
            <strong>{done.name}</strong>.
          </span>
          <button
            type="button"
            onClick={() => downloadBlob(done.blob, done.name)}
            className="rounded-lg bg-emerald-700 px-3 py-1.5 text-sm font-medium text-white hover:bg-emerald-800"
          >
            Download again
          </button>
        </div>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
