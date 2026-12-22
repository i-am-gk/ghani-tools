"use client";

import { useState } from "react";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import { convertPdfToDocx } from "@/lib/pdf-to-docx";

export default function PdfToWordPage() {
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; pages: number; lines: number; tables: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(null);
    setBusy(true);
    try {
      const result = await convertPdfToDocx(f);
      const outName = `${baseName(f.name)}.docx`;
      downloadBlob(result.blob, outName);
      setDone({
        name: outName,
        pages: result.pages,
        lines: result.lines,
        tables: result.tables,
        blob: result.blob,
      });
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, this PDF could not be converted. Please try another PDF file.",
      );
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="PDF to Word"
      description="Upload a PDF and download an editable .docx Word file preserving page layout, colors, fonts, alignment, indentation, tables, and page breaks."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        hint="Accepted: .pdf files (with selectable text)"
        onFiles={(files) => convert(files[0])}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading layout, colors and tables from your PDF…
        </p>
      )}
      {done && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <span className="flex items-center gap-2">
            <Download className="w-5 h-5 shrink-0" />
            Done! Converted {done.pages} page{done.pages > 1 ? "s" : ""}
            {done.tables > 0 ? ` (${done.tables} table${done.tables > 1 ? "s" : ""})` : ""} into{" "}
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
