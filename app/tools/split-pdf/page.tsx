"use client";

import { useState } from "react";
import { PDFDocument } from "pdf-lib";
import { Check, Download, Loader2, Scissors, Trash2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";
import {
  formatPagesToRanges,
  parsePageRanges,
  renderPdfThumbnails,
  type PdfPageThumb,
} from "@/lib/pdf-render";

type SplitMode = "extract-one" | "split-ranges" | "split-all";

export default function SplitPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [thumbs, setThumbs] = useState<PdfPageThumb[]>([]);
  const [selected, setSelected] = useState<Set<number>>(new Set());
  const [rangeText, setRangeText] = useState("");
  const [mode, setMode] = useState<SplitMode>("extract-one");
  const [loading, setLoading] = useState(false);
  const [loadProgress, setLoadProgress] = useState("");
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; summary: string; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function loadPdf(f: File) {
    setError("");
    setDone(null);
    setLoading(true);
    setLoadProgress("Reading PDF pages…");
    setThumbs([]);
    try {
      const ab = await f.arrayBuffer();
      // Validate with pdf-lib upfront so unreadable/locked PDFs report clearly.
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      const total = doc.getPageCount();
      if (total === 0) throw new Error("This PDF has no pages.");

      const rendered = await renderPdfThumbnails(ab, {
        maxWidth: 220,
        onProgress: (d, t) => setLoadProgress(`Rendering page previews (${d}/${t})…`),
      });

      const allPages = new Set(rendered.map((r) => r.pageNumber));
      setFile(f);
      setBuffer(ab);
      setThumbs(rendered);
      setSelected(allPages);
      setRangeText(total === 1 ? "1" : `1-${total}`);
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setThumbs([]);
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    } finally {
      setLoading(false);
      setLoadProgress("");
    }
  }

  function togglePage(pageNum: number) {
    setDone(null);
    setError("");
    setSelected((prev) => {
      const next = new Set(prev);
      if (next.has(pageNum)) next.delete(pageNum);
      else next.add(pageNum);
      setRangeText(formatPagesToRanges(Array.from(next)));
      return next;
    });
  }

  function handleRangeChange(val: string) {
    setRangeText(val);
    setDone(null);
    setError("");
    if (thumbs.length === 0) return;
    const parsed = parsePageRanges(val, thumbs.length);
    if (!parsed.error) {
      setSelected(new Set(parsed.uniquePages));
    }
  }

  function selectAll() {
    const all = thumbs.map((t) => t.pageNumber);
    setSelected(new Set(all));
    setRangeText(formatPagesToRanges(all));
    setDone(null);
    setError("");
  }

  function selectNone() {
    setSelected(new Set());
    setRangeText("");
    setDone(null);
    setError("");
  }

  function clearFile() {
    setFile(null);
    setBuffer(null);
    setThumbs([]);
    setSelected(new Set());
    setRangeText("");
    setDone(null);
    setError("");
  }

  async function runSplit() {
    if (!file || !buffer || thumbs.length === 0) return;
    setError("");
    setDone(null);
    setBusy(true);

    try {
      const src = await PDFDocument.load(buffer, { ignoreEncryption: true });
      const stem = baseName(file.name);

      if (mode === "split-all") {
        const JSZip = (await import("jszip")).default;
        const zip = new JSZip();
        const total = src.getPageCount();
        for (let i = 0; i < total; i++) {
          const single = await PDFDocument.create();
          const [copied] = await single.copyPages(src, [i]);
          single.addPage(copied);
          const bytes = await single.save();
          zip.file(`${stem}-page-${i + 1}.pdf`, bytes);
        }
        const zipBlob = await zip.generateAsync({ type: "blob" });
        const outName = `${stem}-all-pages.zip`;
        downloadBlob(zipBlob, outName);
        setDone({
          name: outName,
          summary: `Split into ${total} separate PDF files (ZIP)`,
          blob: zipBlob,
        });
        return;
      }

      const parsed = parsePageRanges(rangeText, thumbs.length);
      if (parsed.error || parsed.uniquePages.length === 0) {
        setError(parsed.error || "Select at least one page to extract.");
        return;
      }

      if (mode === "extract-one") {
        const outDoc = await PDFDocument.create();
        const indices = parsed.uniquePages.map((p) => p - 1);
        const copied = await outDoc.copyPages(src, indices);
        copied.forEach((p) => outDoc.addPage(p));
        const bytes = new Uint8Array(await outDoc.save());
        const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
        const outName = `${stem}-extracted.pdf`;
        downloadBlob(blob, outName);
        setDone({
          name: outName,
          summary: `Extracted ${parsed.uniquePages.length} page${parsed.uniquePages.length !== 1 ? "s" : ""} (${formatPagesToRanges(parsed.uniquePages)})`,
          blob,
        });
        return;
      }

      // mode === "split-ranges": each comma-separated range becomes its own PDF inside a ZIP (or single PDF if only 1 group)
      if (parsed.groups.length === 1) {
        const outDoc = await PDFDocument.create();
        const copied = await outDoc.copyPages(src, parsed.groups[0].map((p) => p - 1));
        copied.forEach((p) => outDoc.addPage(p));
        const bytes = new Uint8Array(await outDoc.save());
        const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
        const label = formatPagesToRanges(parsed.groups[0]);
        const outName = `${stem}-pages-${label}.pdf`;
        downloadBlob(blob, outName);
        setDone({
          name: outName,
          summary: `Extracted 1 range (pages ${label})`,
          blob,
        });
        return;
      }

      const JSZip = (await import("jszip")).default;
      const zip = new JSZip();
      for (let gIdx = 0; gIdx < parsed.groups.length; gIdx++) {
        const grp = parsed.groups[gIdx];
        const partDoc = await PDFDocument.create();
        const copied = await partDoc.copyPages(src, grp.map((p) => p - 1));
        copied.forEach((p) => partDoc.addPage(p));
        const bytes = await partDoc.save();
        const label = formatPagesToRanges(grp).replace(/\s+/g, "");
        zip.file(`${stem}-part-${gIdx + 1}-p${label}.pdf`, bytes);
      }
      const zipBlob = await zip.generateAsync({ type: "blob" });
      const outName = `${stem}-split.zip`;
      downloadBlob(zipBlob, outName);
      setDone({
        name: outName,
        summary: `Split into ${parsed.groups.length} PDF files (ZIP)`,
        blob: zipBlob,
      });
    } catch (e) {
      console.error(e);
      setError("Sorry, this PDF could not be split. Please try another PDF file.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="Split PDF"
      description="Extract specific pages or ranges (like 1-3, 5), or split every page of a PDF into its own separate file."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        showFiles={false}
        hint="Accepted: .pdf files"
        onFiles={(files) => loadPdf(files[0])}
      />

      {loading && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> {loadProgress || "Loading PDF…"}
        </p>
      )}

      {file && thumbs.length > 0 && !loading && (
        <div className="mt-6 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
            <div className="min-w-0">
              <p className="truncate font-semibold text-stone-900">{file.name}</p>
              <p className="text-xs text-stone-500">
                {thumbs.length} page{thumbs.length !== 1 ? "s" : ""} · {formatSize(file.size)}
              </p>
            </div>
            <button
              type="button"
              onClick={clearFile}
              className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
            >
              <Trash2 className="w-3.5 h-3.5" /> Remove
            </button>
          </div>

          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-4">
            <div className="flex flex-wrap gap-2">
              {[
                { id: "extract-one" as SplitMode, label: "Extract into one PDF" },
                { id: "split-ranges" as SplitMode, label: "Split ranges into separate PDFs (ZIP)" },
                { id: "split-all" as SplitMode, label: "Split every page (ZIP)" },
              ].map((opt) => (
                <button
                  key={opt.id}
                  type="button"
                  onClick={() => {
                    setMode(opt.id);
                    setDone(null);
                    setError("");
                  }}
                  className={`rounded-xl px-3.5 py-2 text-xs sm:text-sm font-medium transition-colors ${
                    mode === opt.id
                      ? "bg-orange-600 text-white shadow-sm"
                      : "bg-stone-100 text-stone-700 hover:bg-stone-200"
                  }`}
                >
                  {opt.label}
                </button>
              ))}
            </div>

            {mode !== "split-all" ? (
              <div className="space-y-2">
                <div className="flex flex-wrap items-center justify-between gap-2">
                  <label className="text-sm font-medium text-stone-700">
                    Pages or ranges (click thumbnails below or type):
                  </label>
                  <div className="flex items-center gap-2 text-xs">
                    <button
                      type="button"
                      onClick={selectAll}
                      className="text-orange-700 hover:underline font-medium"
                    >
                      Select all
                    </button>
                    <span className="text-stone-300">|</span>
                    <button
                      type="button"
                      onClick={selectNone}
                      className="text-stone-500 hover:underline"
                    >
                      Clear selection
                    </button>
                  </div>
                </div>
                <input
                  type="text"
                  value={rangeText}
                  onChange={(e) => handleRangeChange(e.target.value)}
                  placeholder="e.g. 1-3, 5"
                  className="w-full rounded-xl border border-stone-300 bg-white px-3.5 py-2.5 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                />
                <p className="text-xs text-stone-500">
                  {mode === "extract-one"
                    ? `Selected: ${selected.size} of ${thumbs.length} page${thumbs.length !== 1 ? "s" : ""}. All selected pages will be saved into one PDF.`
                    : "Each comma-separated range (e.g. 1-2, 3-5) becomes its own PDF file inside a ZIP archive."}
                </p>
              </div>
            ) : (
              <p className="text-sm text-stone-600">
                Every page (1 to {thumbs.length}) will be saved as an individual PDF inside a single ZIP file.
              </p>
            )}

            <button
              type="button"
              onClick={runSplit}
              disabled={busy}
              className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
            >
              {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Scissors className="w-5 h-5" />}
              {busy
                ? "Splitting PDF…"
                : mode === "split-all"
                  ? `Split all ${thumbs.length} pages (ZIP)`
                  : mode === "split-ranges"
                    ? "Split ranges (ZIP)"
                    : "Extract PDF"}
            </button>
          </div>

          {done && (
            <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
              <span className="flex items-center gap-2 text-sm">
                <Download className="w-5 h-5 shrink-0" />
                Done! {done.summary} → <strong>{done.name}</strong>.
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
            <p className="rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3 text-sm">{error}</p>
          )}

          <div>
            <p className="text-xs font-medium text-stone-500 mb-3">
              Page previews — {mode === "split-all" ? "all pages will be split" : "click any page to toggle selection"}
            </p>
            <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-4">
              {thumbs.map((t) => {
                const isSelected = mode === "split-all" || selected.has(t.pageNumber);
                return (
                  <button
                    key={t.pageNumber}
                    type="button"
                    disabled={mode === "split-all"}
                    onClick={() => togglePage(t.pageNumber)}
                    className={`group relative rounded-2xl border-2 bg-white p-2.5 text-left transition ${
                      isSelected
                        ? "border-orange-500 ring-2 ring-orange-200/70 shadow-sm"
                        : "border-stone-200 opacity-60 hover:opacity-90"
                    } disabled:cursor-default`}
                  >
                    <span
                      className={`absolute top-3.5 right-3.5 w-6 h-6 rounded-full flex items-center justify-center text-xs font-bold ${
                        isSelected ? "bg-orange-600 text-white" : "bg-stone-200 text-stone-500"
                      }`}
                    >
                      {isSelected ? <Check className="w-3.5 h-3.5" /> : t.pageNumber}
                    </span>
                    <div className="aspect-[3/4] w-full rounded-lg bg-stone-100 overflow-hidden flex items-center justify-center border border-stone-200">
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      <img
                        src={t.dataUrl}
                        alt={`Page ${t.pageNumber}`}
                        className="max-h-full max-w-full object-contain"
                      />
                    </div>
                    <p className="mt-2 text-center text-xs font-medium text-stone-700">
                      Page {t.pageNumber}
                    </p>
                  </button>
                );
              })}
            </div>
          </div>
        </div>
      )}

      {!file && error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
