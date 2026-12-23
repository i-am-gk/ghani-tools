"use client";

import { useState } from "react";
import { PDFDocument } from "pdf-lib";
import { ArrowDown, ArrowUp, Download, Loader2, Trash2, X } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, formatSize } from "@/lib/helpers";

type PdfEntry = {
  file: File;
  pages: number;
};

export default function MergePdfPage() {
  const [entries, setEntries] = useState<PdfEntry[]>([]);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ pages: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function addFiles(list: File[]) {
    setError("");
    setDone(null);
    const added: PdfEntry[] = [];
    const failed: string[] = [];

    for (const f of list) {
      try {
        const bytes = await f.arrayBuffer();
        const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
        added.push({ file: f, pages: doc.getPageCount() });
      } catch (e) {
        const msg = e instanceof Error ? e.message : "";
        if (/encrypt|password/i.test(msg)) {
          failed.push(`${f.name} (password-protected)`);
        } else {
          failed.push(`${f.name} (unreadable PDF)`);
        }
      }
    }

    if (added.length > 0) {
      setEntries((prev) => [...prev, ...added]);
    }
    if (failed.length > 0) {
      setError(`Could not load: ${failed.join(", ")}. Please unlock or repair those PDFs first.`);
    }
  }

  function move(index: number, direction: -1 | 1) {
    setEntries((prev) => {
      const next = [...prev];
      const target = index + direction;
      if (target < 0 || target >= next.length) return prev;
      [next[index], next[target]] = [next[target], next[index]];
      return next;
    });
  }

  function remove(index: number) {
    setEntries((prev) => prev.filter((_, i) => i !== index));
    setDone(null);
  }

  function clearAll() {
    setEntries([]);
    setDone(null);
    setError("");
  }

  async function merge() {
    setError("");
    setDone(null);
    setBusy(true);
    try {
      const merged = await PDFDocument.create();
      for (const entry of entries) {
        const bytes = await entry.file.arrayBuffer();
        const pdf = await PDFDocument.load(bytes, { ignoreEncryption: true });
        const pages = await merged.copyPages(pdf, pdf.getPageIndices());
        pages.forEach((p) => merged.addPage(p));
      }
      const out = await merged.save();
      const bytes = new Uint8Array(out);
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
      downloadBlob(blob, "merged.pdf");
      setDone({ pages: merged.getPageCount(), blob });
    } catch (e) {
      console.error(e);
      setError("Sorry, these PDFs could not be merged. Please make sure none are encrypted or corrupted.");
    } finally {
      setBusy(false);
    }
  }

  const totalPages = entries.reduce((sum, e) => sum + e.pages, 0);

  return (
    <ToolLayout
      title="Merge PDF"
      description="Upload two or more PDFs. Reorder them with the arrows, see page counts, and merge them into one PDF."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        multiple
        showFiles={false}
        hint="Accepted: .pdf files — add as many as you like"
        onFiles={addFiles}
      />

      {entries.length > 0 && (
        <div className="mt-6 space-y-4">
          <div className="flex items-center justify-between">
            <span className="text-sm font-medium text-stone-700">
              {entries.length} PDF{entries.length > 1 ? "s" : ""} · {totalPages} total page{totalPages !== 1 ? "s" : ""}
            </span>
            <button
              type="button"
              onClick={clearAll}
              className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
            >
              <Trash2 className="w-3.5 h-3.5" /> Clear
            </button>
          </div>

          <ul className="space-y-2">
            {entries.map((entry, i) => (
              <li
                key={`${entry.file.name}-${entry.file.size}-${i}`}
                className="flex items-center gap-2 bg-white border border-stone-200 rounded-xl px-3 py-2"
              >
                <span className="w-6 h-6 shrink-0 rounded-full bg-orange-100 text-orange-700 text-xs font-bold flex items-center justify-center">
                  {i + 1}
                </span>
                <span className="flex-1 min-w-0">
                  <span className="block truncate text-sm font-medium text-stone-800">{entry.file.name}</span>
                  <span className="block text-xs text-stone-400">
                    {entry.pages} page{entry.pages !== 1 ? "s" : ""} · {formatSize(entry.file.size)}
                  </span>
                </span>
                <button
                  type="button"
                  onClick={() => move(i, -1)}
                  disabled={i === 0}
                  aria-label="Move up"
                  className="p-1.5 rounded-lg text-stone-500 hover:bg-stone-100 disabled:opacity-30"
                >
                  <ArrowUp className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => move(i, 1)}
                  disabled={i === entries.length - 1}
                  aria-label="Move down"
                  className="p-1.5 rounded-lg text-stone-500 hover:bg-stone-100 disabled:opacity-30"
                >
                  <ArrowDown className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={() => remove(i)}
                  aria-label="Remove"
                  className="p-1.5 rounded-lg text-red-500 hover:bg-red-50"
                >
                  <X className="w-4 h-4" />
                </button>
              </li>
            ))}
          </ul>

          {entries.length >= 2 ? (
            <button
              type="button"
              onClick={merge}
              disabled={busy}
              className="inline-flex items-center gap-2 rounded-xl bg-orange-600 text-white font-semibold px-5 py-3 hover:bg-orange-700 disabled:opacity-60"
            >
              {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Download className="w-5 h-5" />}
              {busy ? "Merging…" : `Merge ${entries.length} PDFs (${totalPages} pages)`}
            </button>
          ) : (
            <p className="text-sm text-stone-500">Add at least one more PDF to merge.</p>
          )}
        </div>
      )}

      {done && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <span className="flex items-center gap-2">
            <Download className="w-5 h-5 shrink-0" />
            Done! Merged {done.pages} page{done.pages !== 1 ? "s" : ""} into <strong>merged.pdf</strong>.
          </span>
          <button
            type="button"
            onClick={() => downloadBlob(done.blob, "merged.pdf")}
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
