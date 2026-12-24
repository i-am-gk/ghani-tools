"use client";

import { useState } from "react";
import { degrees, PDFDocument } from "pdf-lib";
import {
  ArrowLeft,
  ArrowRight,
  Download,
  Loader2,
  RotateCcw,
  RotateCw,
  Trash2,
  Undo2,
} from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";
import { renderPdfThumbnails } from "@/lib/pdf-render";

type PageItem = {
  id: string;
  originalPage: number; // 1-based
  dataUrl: string;
  rotation: number; // additional degrees clockwise: 0, 90, 180, 270
  deleted: boolean;
};

export default function OrganizePdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [pages, setPages] = useState<PageItem[]>([]);
  const [loading, setLoading] = useState(false);
  const [loadProgress, setLoadProgress] = useState("");
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; kept: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function loadPdf(f: File) {
    setError("");
    setDone(null);
    setLoading(true);
    setLoadProgress("Reading PDF pages…");
    setPages([]);
    try {
      const ab = await f.arrayBuffer();
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      if (doc.getPageCount() === 0) throw new Error("This PDF has no pages.");

      const thumbs = await renderPdfThumbnails(ab, {
        maxWidth: 240,
        onProgress: (d, t) => setLoadProgress(`Rendering thumbnails (${d}/${t})…`),
      });

      setFile(f);
      setBuffer(ab);
      setPages(
        thumbs.map((t) => ({
          id: `p-${t.pageNumber}`,
          originalPage: t.pageNumber,
          dataUrl: t.dataUrl,
          rotation: 0,
          deleted: false,
        })),
      );
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setPages([]);
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    } finally {
      setLoading(false);
      setLoadProgress("");
    }
  }

  function move(index: number, delta: -1 | 1) {
    setDone(null);
    setPages((prev) => {
      const target = index + delta;
      if (target < 0 || target >= prev.length) return prev;
      const next = [...prev];
      [next[index], next[target]] = [next[target], next[index]];
      return next;
    });
  }

  function rotate(index: number, deltaDeg: -90 | 90) {
    setDone(null);
    setPages((prev) =>
      prev.map((p, i) => (i === index ? { ...p, rotation: (p.rotation + deltaDeg + 360) % 360 } : p)),
    );
  }

  function toggleDelete(index: number) {
    setDone(null);
    setPages((prev) => prev.map((p, i) => (i === index ? { ...p, deleted: !p.deleted } : p)));
  }

  function rotateAll(deltaDeg: 90 | -90) {
    setDone(null);
    setPages((prev) => prev.map((p) => (p.deleted ? p : { ...p, rotation: (p.rotation + deltaDeg + 360) % 360 })));
  }

  function reverseOrder() {
    setDone(null);
    setPages((prev) => [...prev].reverse());
  }

  function resetAll() {
    setDone(null);
    setError("");
    setPages((prev) =>
      [...prev]
        .sort((a, b) => a.originalPage - b.originalPage)
        .map((p) => ({ ...p, rotation: 0, deleted: false })),
    );
  }

  function clearFile() {
    setFile(null);
    setBuffer(null);
    setPages([]);
    setDone(null);
    setError("");
  }

  async function saveOrganizedPdf() {
    if (!file || !buffer) return;
    const active = pages.filter((p) => !p.deleted);
    if (active.length === 0) {
      setError("Keep at least one page before saving.");
      return;
    }

    setError("");
    setDone(null);
    setBusy(true);
    try {
      const src = await PDFDocument.load(buffer, { ignoreEncryption: true });
      const out = await PDFDocument.create();
      const copied = await out.copyPages(
        src,
        active.map((p) => p.originalPage - 1),
      );
      copied.forEach((pdfPage, idx) => {
        const extraRot = active[idx].rotation;
        if (extraRot !== 0) {
          const existing = pdfPage.getRotation().angle || 0;
          pdfPage.setRotation(degrees((existing + extraRot) % 360));
        }
        out.addPage(pdfPage);
      });
      const bytes = new Uint8Array(await out.save());
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
      const outName = `${baseName(file.name)}-organized.pdf`;
      downloadBlob(blob, outName);
      setDone({ name: outName, kept: active.length, blob });
    } catch (e) {
      console.error(e);
      setError("Sorry, the organized PDF could not be saved. Please try another PDF file.");
    } finally {
      setBusy(false);
    }
  }

  const activeCount = pages.filter((p) => !p.deleted).length;
  const deletedCount = pages.length - activeCount;

  return (
    <ToolLayout
      title="Organize PDF"
      description="Reorder pages, rotate sideways scans, and remove unwanted or blank pages — then save a clean lossless PDF."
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

      {file && pages.length > 0 && !loading && (
        <div className="mt-6 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
            <div className="min-w-0">
              <p className="truncate font-semibold text-stone-900">{file.name}</p>
              <p className="text-xs text-stone-500">
                {activeCount} page{activeCount !== 1 ? "s" : ""} kept
                {deletedCount > 0 ? ` · ${deletedCount} removed` : ""} · {formatSize(file.size)}
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => rotateAll(90)}
                className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-700 hover:bg-stone-50"
              >
                <RotateCw className="w-3.5 h-3.5" /> Rotate all
              </button>
              <button
                type="button"
                onClick={reverseOrder}
                className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-700 hover:bg-stone-50"
              >
                Reverse order
              </button>
              <button
                type="button"
                onClick={resetAll}
                className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
              >
                Reset
              </button>
              <button
                type="button"
                onClick={clearFile}
                className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-red-600 hover:bg-red-50"
              >
                <Trash2 className="w-3.5 h-3.5" /> Clear
              </button>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <button
              type="button"
              onClick={saveOrganizedPdf}
              disabled={busy || activeCount === 0}
              className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
            >
              {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Download className="w-5 h-5" />}
              {busy ? "Saving PDF…" : `Save Organized PDF (${activeCount} page${activeCount !== 1 ? "s" : ""})`}
            </button>
          </div>

          {done && (
            <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
              <span className="flex items-center gap-2 text-sm">
                <Download className="w-5 h-5 shrink-0" />
                Done! Saved <strong>{done.name}</strong> ({done.kept} page{done.kept !== 1 ? "s" : ""}).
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

          <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 gap-4">
            {pages.map((p, idx) => (
              <div
                key={p.id}
                className={`rounded-2xl border bg-white p-2.5 flex flex-col transition ${
                  p.deleted
                    ? "border-red-200 bg-red-50/40 opacity-55"
                    : "border-stone-200 shadow-sm"
                }`}
              >
                <div className="flex items-center justify-between text-xs mb-2">
                  <span className="font-semibold text-stone-700">
                    {p.deleted ? "Removed" : `#${idx + 1}`}
                  </span>
                  <span className="text-stone-400">
                    Orig p.{p.originalPage}
                    {p.rotation !== 0 ? ` · ${p.rotation}°` : ""}
                  </span>
                </div>

                <div className="aspect-[3/4] w-full rounded-lg bg-stone-100 overflow-hidden flex items-center justify-center border border-stone-200">
                  {/* eslint-disable-next-line @next/next/no-img-element */}
                  <img
                    src={p.dataUrl}
                    alt={`Page ${p.originalPage}`}
                    style={{ transform: `rotate(${p.rotation}deg)` }}
                    className="max-h-[82%] max-w-[82%] object-contain transition-transform duration-150"
                  />
                </div>

                <div className="mt-2.5 flex items-center justify-between gap-1">
                  <button
                    type="button"
                    onClick={() => move(idx, -1)}
                    disabled={idx === 0}
                    aria-label="Move page earlier"
                    title="Move earlier"
                    className="p-1.5 rounded-lg text-stone-600 hover:bg-stone-100 disabled:opacity-25"
                  >
                    <ArrowLeft className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => rotate(idx, -90)}
                    disabled={p.deleted}
                    aria-label="Rotate left 90 degrees"
                    title="Rotate left"
                    className="p-1.5 rounded-lg text-stone-600 hover:bg-stone-100 disabled:opacity-25"
                  >
                    <RotateCcw className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => rotate(idx, 90)}
                    disabled={p.deleted}
                    aria-label="Rotate right 90 degrees"
                    title="Rotate right"
                    className="p-1.5 rounded-lg text-stone-600 hover:bg-stone-100 disabled:opacity-25"
                  >
                    <RotateCw className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => move(idx, 1)}
                    disabled={idx === pages.length - 1}
                    aria-label="Move page later"
                    title="Move later"
                    className="p-1.5 rounded-lg text-stone-600 hover:bg-stone-100 disabled:opacity-25"
                  >
                    <ArrowRight className="w-4 h-4" />
                  </button>
                  <button
                    type="button"
                    onClick={() => toggleDelete(idx)}
                    aria-label={p.deleted ? "Restore page" : "Remove page"}
                    title={p.deleted ? "Restore page" : "Remove page"}
                    className={`p-1.5 rounded-lg ${
                      p.deleted
                        ? "text-emerald-700 hover:bg-emerald-100"
                        : "text-red-500 hover:bg-red-50"
                    }`}
                  >
                    {p.deleted ? <Undo2 className="w-4 h-4" /> : <Trash2 className="w-4 h-4" />}
                  </button>
                </div>
              </div>
            ))}
          </div>
        </div>
      )}

      {!file && error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
