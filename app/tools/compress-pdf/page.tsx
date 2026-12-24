"use client";

import { useState } from "react";
import { PDFDocument } from "pdf-lib";
import { Download, Loader2, Minimize2, Trash2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";

type CompressionLevel = "light" | "balanced" | "maximum";

const LEVELS: {
  id: CompressionLevel;
  label: string;
  desc: string;
  scale: number;
  quality: number;
}[] = [
  {
    id: "light",
    label: "Light (High quality)",
    desc: "Crisp text & photos, modest size reduction",
    scale: 1.6,
    quality: 0.82,
  },
  {
    id: "balanced",
    label: "Balanced (Recommended)",
    desc: "Best mix of clarity and smaller file size",
    scale: 1.25,
    quality: 0.65,
  },
  {
    id: "maximum",
    label: "Maximum compression",
    desc: "Smallest size for strict upload limits",
    scale: 0.95,
    quality: 0.45,
  },
];

const WORKER_SRC = "/pdf.worker.min.js";

export default function CompressPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [level, setLevel] = useState<CompressionLevel>("balanced");
  const [busy, setBusy] = useState(false);
  const [progress, setProgress] = useState(0);
  const [status, setStatus] = useState("");
  const [done, setDone] = useState<{
    name: string;
    originalSize: number;
    newSize: number;
    savedPct: number;
    methodNote: string;
    blob: Blob;
  } | null>(null);
  const [error, setError] = useState("");

  async function handleFile(f: File) {
    setError("");
    setDone(null);
    try {
      const ab = await f.arrayBuffer();
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      const count = doc.getPageCount();
      if (count === 0) throw new Error("This PDF has no pages.");
      setFile(f);
      setBuffer(ab);
      setPageCount(count);
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setPageCount(0);
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    }
  }

  function clearFile() {
    setFile(null);
    setBuffer(null);
    setPageCount(0);
    setDone(null);
    setError("");
    setProgress(0);
    setStatus("");
  }

  async function runCompress() {
    if (!file || !buffer) return;
    setError("");
    setDone(null);
    setBusy(true);
    setProgress(5);
    setStatus("Optimizing PDF structure…");

    try {
      const cfg = LEVELS.find((l) => l.id === level) || LEVELS[1];

      // 1) Lossless structural re-save via pdf-lib (removes unused objects & enables object streams).
      let losslessBytes: Uint8Array | null = null;
      try {
        const srcDoc = await PDFDocument.load(buffer, { ignoreEncryption: true });
        losslessBytes = await srcDoc.save({ useObjectStreams: true, addDefaultPage: false });
      } catch {
        // Ignore if lossless re-save fails; raster path handles it.
      }

      // 2) Render each page to compressed JPEG inside a clean PDF matching exact original page dimensions.
      setStatus("Compressing pages…");
      const pdfjs = await import("pdfjs-dist");
      pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;
      const copy = new Uint8Array(buffer).slice();
      const pdf = await pdfjs.getDocument({ data: copy }).promise;

      const outDoc = await PDFDocument.create();

      for (let i = 1; i <= pdf.numPages; i++) {
        setStatus(`Compressing page ${i} of ${pdf.numPages}…`);
        setProgress(Math.round(10 + ((i - 1) / pdf.numPages) * 82));

        const page = await pdf.getPage(i);
        const vp1 = page.getViewport({ scale: 1 });
        const vp = page.getViewport({ scale: cfg.scale });

        const canvas = document.createElement("canvas");
        canvas.width = Math.max(1, Math.round(vp.width));
        canvas.height = Math.max(1, Math.round(vp.height));
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("Canvas context unavailable");

        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;

        const jpegBlob = await new Promise<Blob>((resolve, reject) => {
          canvas.toBlob(
            (b) => (b ? resolve(b) : reject(new Error(`Failed to compress page ${i}`))),
            "image/jpeg",
            cfg.quality,
          );
        });
        const jpegBytes = new Uint8Array(await jpegBlob.arrayBuffer());
        const embedded = await outDoc.embedJpg(jpegBytes);
        const newPage = outDoc.addPage([vp1.width, vp1.height]);
        newPage.drawImage(embedded, {
          x: 0,
          y: 0,
          width: vp1.width,
          height: vp1.height,
        });
      }

      setProgress(95);
      setStatus("Finalizing compressed PDF…");
      const rasterBytes = await outDoc.save({ useObjectStreams: true });

      // Pick the smallest valid output so tiny text-only PDFs never get accidentally bloated!
      let bestBytes: Uint8Array = rasterBytes;
      let methodNote = `${cfg.label} applied`;

      if (losslessBytes && losslessBytes.byteLength < bestBytes.byteLength) {
        bestBytes = losslessBytes;
        methodNote = "Lossless structure optimization kept the smallest size (original vector quality preserved)";
      }
      if (bestBytes.byteLength >= file.size) {
        if (losslessBytes && losslessBytes.byteLength <= file.size) {
          bestBytes = losslessBytes;
          methodNote = "This PDF is already tightly compressed — saved lossless optimized copy";
        } else {
          bestBytes = new Uint8Array(buffer);
          methodNote = "This PDF is already as small as possible — kept original file without quality loss";
        }
      }

      const blob = new Blob([new Uint8Array(bestBytes).buffer as ArrayBuffer], {
        type: "application/pdf",
      });
      const outName = `${baseName(file.name)}-compressed.pdf`;
      const savedPct = Math.max(0, Math.round(((file.size - blob.size) / Math.max(1, file.size)) * 100));

      downloadBlob(blob, outName);
      setProgress(100);
      setDone({
        name: outName,
        originalSize: file.size,
        newSize: blob.size,
        savedPct,
        methodNote,
        blob,
      });
    } catch (e) {
      console.error(e);
      setError("Sorry, this PDF could not be compressed. Please try another PDF file.");
    } finally {
      setBusy(false);
      setStatus("");
    }
  }

  return (
    <ToolLayout
      title="Compress PDF"
      description="Shrink large PDF files for email attachments, university portals, and upload limits — 100% private in your browser."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        showFiles={false}
        hint="Accepted: .pdf files"
        onFiles={(files) => handleFile(files[0])}
      />

      {file && buffer && (
        <div className="mt-6 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
            <div className="min-w-0">
              <p className="truncate font-semibold text-stone-900">{file.name}</p>
              <p className="text-xs text-stone-500">
                {pageCount} page{pageCount !== 1 ? "s" : ""} · Original size:{" "}
                <strong className="text-stone-700">{formatSize(file.size)}</strong>
              </p>
            </div>
            <button
              type="button"
              onClick={clearFile}
              disabled={busy}
              className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50 disabled:opacity-50"
            >
              <Trash2 className="w-3.5 h-3.5" /> Remove
            </button>
          </div>

          <div className="grid gap-3 sm:grid-cols-3">
            {LEVELS.map((opt) => (
              <button
                key={opt.id}
                type="button"
                disabled={busy}
                onClick={() => {
                  setLevel(opt.id);
                  setDone(null);
                }}
                className={`rounded-2xl border-2 p-4 text-left transition ${
                  level === opt.id
                    ? "border-orange-500 bg-orange-50/60 shadow-sm"
                    : "border-stone-200 bg-white hover:border-stone-300"
                } disabled:opacity-60`}
              >
                <p className="text-sm font-semibold text-stone-900">{opt.label}</p>
                <p className="mt-1 text-xs text-stone-500">{opt.desc}</p>
              </button>
            ))}
          </div>

          <button
            type="button"
            onClick={runCompress}
            disabled={busy}
            className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
          >
            {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Minimize2 className="w-5 h-5" />}
            {busy ? "Compressing PDF…" : "Compress PDF"}
          </button>

          {busy && (
            <div>
              <p className="text-sm font-medium text-orange-700">{status || "Working…"}</p>
              <div className="mt-2 h-2.5 rounded-full bg-stone-200 overflow-hidden">
                <div className="h-full bg-orange-600 transition-all" style={{ width: `${progress}%` }} />
              </div>
            </div>
          )}

          {done && (
            <div className="rounded-2xl bg-emerald-50 border border-emerald-200 text-emerald-900 p-4 space-y-2">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <span className="flex items-center gap-2 text-sm font-semibold">
                  <Download className="w-5 h-5 shrink-0 text-emerald-700" />
                  {formatSize(done.originalSize)} → {formatSize(done.newSize)}
                  {done.savedPct > 0 && (
                    <span className="rounded-full bg-emerald-700 px-2.5 py-0.5 text-xs font-bold text-white">
                      {done.savedPct}% smaller
                    </span>
                  )}
                </span>
                <button
                  type="button"
                  onClick={() => downloadBlob(done.blob, done.name)}
                  className="rounded-lg bg-emerald-700 px-3 py-1.5 text-sm font-medium text-white hover:bg-emerald-800"
                >
                  Download again
                </button>
              </div>
              <p className="text-xs text-emerald-800">{done.methodNote}</p>
            </div>
          )}
        </div>
      )}

      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3 text-sm">{error}</p>
      )}
    </ToolLayout>
  );
}
