"use client";

import { useState } from "react";
import { Document, Packer, PageBreak, Paragraph, TextRun } from "docx";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";
import { extractPdfStructuredPages } from "@/lib/pdf";

export default function PdfToWordPage() {
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; pages: number; lines: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(null);
    setBusy(true);
    try {
      const pages = await extractPdfStructuredPages(f);
      const totalLines = pages.reduce((sum, lines) => sum + lines.length, 0);
      if (totalLines === 0) {
        throw new Error("No text found — this PDF may be a scanned image. Try Image to Text instead.");
      }

      const paragraphs: Paragraph[] = [];
      pages.forEach((lines, pageIndex) => {
        if (pageIndex > 0 && paragraphs.length > 0) {
          paragraphs.push(new Paragraph({ children: [new PageBreak()] }));
        }
        lines.forEach((line) => {
          const isMonoLine = line.runs.length > 0 && line.runs.every((r) => r.mono || !r.text.trim());
          const runs = line.runs.map((r, idx) => {
            // When non-mono paragraphs use Word indent, strip synthetic leading pad spaces.
            const text = !isMonoLine && idx === 0 && line.indentPt > 10 ? r.text.replace(/^\s+/, "") : r.text;
            return new TextRun({
              text,
              bold: r.bold,
              italics: r.italic,
              font: r.mono ? "Consolas" : undefined,
              size: Math.round(Math.max(14, Math.min(r.fontSize * 2, 72))),
            });
          });

          paragraphs.push(
            new Paragraph({
              spacing: {
                before: line.spaceBefore ? 120 : 0,
                after: 40,
              },
              indent: !isMonoLine && line.indentPt > 10
                ? { left: Math.min(Math.round(line.indentPt * 20), 4320) }
                : undefined,
              children: runs.length > 0 ? runs : [new TextRun(line.text)],
            }),
          );
        });
      });

      const doc = new Document({ sections: [{ children: paragraphs }] });
      const blob = await Packer.toBlob(doc);
      const outName = `${baseName(f.name)}.docx`;
      downloadBlob(blob, outName);
      setDone({ name: outName, pages: pages.length, lines: totalLines, blob });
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
      description="Upload a PDF and download an editable .docx Word file preserving lines, indentation, bold/italic styles, monospace code and page breaks."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        hint="Accepted: .pdf files (with selectable text)"
        onFiles={(files) => convert(files[0])}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading your PDF…
        </p>
      )}
      {done && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <span className="flex items-center gap-2">
            <Download className="w-5 h-5 shrink-0" />
            Done! Converted {done.pages} page{done.pages > 1 ? "s" : ""} ({done.lines} lines) into{" "}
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
