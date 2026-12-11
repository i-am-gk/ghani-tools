"use client";

import { useState } from "react";
import { jsPDF } from "jspdf";
import autoTable from "jspdf-autotable";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";

export default function ExcelToPdfPage() {
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(false);
    setBusy(true);
    try {
      const XLSX = await import("xlsx");
      const data = await f.arrayBuffer();
      const wb = XLSX.read(data, { type: "array" });
      const sheetName = wb.SheetNames[0];
      if (!sheetName) throw new Error("No sheet found in this file.");
      const rows = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheetName], { header: 1 });
      const clean = rows.filter((r) => r.some((c) => c !== null && c !== undefined && String(c).trim() !== ""));
      if (clean.length === 0) throw new Error("This spreadsheet looks empty.");

      const head = [clean[0].map((c) => String(c ?? ""))];
      const body = clean.slice(1).map((r) => r.map((c) => String(c ?? "")));

      const pdf = new jsPDF({
        orientation: head[0].length > 4 ? "landscape" : "portrait",
        unit: "pt",
        format: "a4",
      });
      autoTable(pdf, {
        head,
        body,
        startY: 40,
        styles: { fontSize: 9, cellPadding: 5 },
        headStyles: { fillColor: [234, 88, 12] },
        alternateRowStyles: { fillColor: [250, 247, 242] },
      });
      downloadBlob(pdf.output("blob"), `${baseName(f.name)}.pdf`);
      setDone(true);
    } catch (e) {
      console.error(e);
      setError("Sorry, this spreadsheet could not be converted. Please try a normal .xlsx, .xls or .csv file.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="Excel to PDF"
      description="Upload an Excel or CSV file and download it as a PDF table. The first sheet is converted."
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
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF has been downloaded.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
