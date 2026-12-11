"use client";

import { useState } from "react";
import { Document, Packer, Paragraph, TextRun } from "docx";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import { extractPdfPages } from "@/lib/pdf";

export default function PdfToWordPage() {
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(false);
    setBusy(true);
    try {
      const pages = await extractPdfPages(f);
      const allLines = pages.flat();
      if (allLines.length === 0) throw new Error("No text found — this PDF may be a scanned image. Try Image to Text instead.");

      // One paragraph per line, so code and tables keep their line shape;
      // a blank paragraph between pages.
      const paragraphs: Paragraph[] = [];
      pages.forEach((lines, pageIndex) => {
        if (pageIndex > 0) paragraphs.push(new Paragraph({ children: [] }));
        lines.forEach((line) => {
          paragraphs.push(new Paragraph({ children: [new TextRun(line)] }));
        });
      });
      const doc = new Document({ sections: [{ children: paragraphs }] });
      const blob = await Packer.toBlob(doc);
      downloadBlob(blob, `${baseName(f.name)}.docx`);
      setDone(true);
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, this PDF could not be converted. Please try another PDF file."
      );
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="PDF to Word"
      description="Upload a PDF and download an editable .docx Word file with the text from it. Works on PDFs that contain real text (not scanned images)."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        hint="Accepted: .pdf files"
        onFiles={(files) => convert(files[0])}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading your PDF…
        </p>
      )}
      {done && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your Word file has been downloaded.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
