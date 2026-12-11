"use client";

import { useState } from "react";
import { PDFDocument } from "pdf-lib";
import { ArrowDown, ArrowUp, Download, Loader2, X } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, formatSize } from "@/lib/helpers";

export default function MergePdfPage() {
  const [files, setFiles] = useState<File[]>([]);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [error, setError] = useState("");

  function addFiles(list: File[]) {
    setFiles((prev) => [...prev, ...list]);
    setDone(false);
    setError("");
  }

  function move(index: number, direction: -1 | 1) {
    setFiles((prev) => {
      const next = [...prev];
      const target = index + direction;
      if (target < 0 || target >= next.length) return prev;
      [next[index], next[target]] = [next[target], next[index]];
      return next;
    });
  }

  function remove(index: number) {
    setFiles((prev) => prev.filter((_, i) => i !== index));
  }

  async function merge() {
    setError("");
    setDone(false);
    setBusy(true);
    try {
      const merged = await PDFDocument.create();
      for (const f of files) {
        const bytes = await f.arrayBuffer();
        const pdf = await PDFDocument.load(bytes);
        const pages = await merged.copyPages(pdf, pdf.getPageIndices());
        pages.forEach((p) => merged.addPage(p));
      }
      const out = await merged.save();
      const bytes = new Uint8Array(out);
      downloadBlob(new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" }), "merged.pdf");
      setDone(true);
    } catch (e) {
      console.error(e);
      setError("Sorry, these PDFs could not be merged. Please try normal PDF files.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="Merge PDF"
      description="Upload two or more PDFs. Use the arrows to change the order, then merge them into one PDF."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        multiple
        hint="Accepted: .pdf files — add as many as you like"
        onFiles={addFiles}
      />

      {files.length > 0 && (
        <ul className="mt-6 space-y-2">
          {files.map((f, i) => (
            <li
              key={`${f.name}-${i}`}
              className="flex items-center gap-2 bg-white border border-slate-200 rounded-xl px-3 py-2"
            >
              <span className="w-6 h-6 shrink-0 rounded-full bg-indigo-100 text-indigo-700 text-xs font-bold flex items-center justify-center">
                {i + 1}
              </span>
              <span className="flex-1 min-w-0">
                <span className="block truncate text-sm font-medium text-slate-800">{f.name}</span>
                <span className="block text-xs text-slate-400">{formatSize(f.size)}</span>
              </span>
              <button
                onClick={() => move(i, -1)}
                disabled={i === 0}
                aria-label="Move up"
                className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 disabled:opacity-30"
              >
                <ArrowUp className="w-4 h-4" />
              </button>
              <button
                onClick={() => move(i, 1)}
                disabled={i === files.length - 1}
                aria-label="Move down"
                className="p-1.5 rounded-lg text-slate-500 hover:bg-slate-100 disabled:opacity-30"
              >
                <ArrowDown className="w-4 h-4" />
              </button>
              <button
                onClick={() => remove(i)}
                aria-label="Remove"
                className="p-1.5 rounded-lg text-red-500 hover:bg-red-50"
              >
                <X className="w-4 h-4" />
              </button>
            </li>
          ))}
        </ul>
      )}

      {files.length >= 2 && (
        <button
          onClick={merge}
          disabled={busy}
          className="mt-6 inline-flex items-center gap-2 rounded-xl bg-indigo-600 text-white font-medium px-5 py-3 hover:bg-indigo-700 disabled:opacity-60"
        >
          {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Download className="w-5 h-5" />}
          {busy ? "Merging…" : `Merge ${files.length} PDFs`}
        </button>
      )}
      {files.length === 1 && (
        <p className="mt-4 text-sm text-slate-500">Add at least one more PDF to merge.</p>
      )}

      {done && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your merged PDF (merged.pdf) has been downloaded.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
