"use client";

import { useEffect, useRef, useState } from "react";
import { Archive, Download, Loader2, SlidersHorizontal, Trash2, X } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";

type OutputFormat = "keep" | "image/jpeg" | "image/png" | "image/webp";
type ResizePreset = "original" | "1920" | "1280" | "800";

type ConvertedItem = {
  id: string;
  originalFile: File;
  origW: number;
  origH: number;
  outW: number;
  outH: number;
  outName: string;
  outBlob: Blob;
  previewUrl: string;
};

function loadImg(file: File): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      URL.revokeObjectURL(url);
      resolve(img);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error(`Could not decode ${file.name}`));
    };
    img.src = url;
  });
}

function resolveMime(file: File, fmt: OutputFormat): { mime: string; ext: string } {
  if (fmt === "image/jpeg") return { mime: "image/jpeg", ext: "jpg" };
  if (fmt === "image/png") return { mime: "image/png", ext: "png" };
  if (fmt === "image/webp") return { mime: "image/webp", ext: "webp" };
  const t = (file.type || "").toLowerCase();
  if (t.includes("png")) return { mime: "image/png", ext: "png" };
  if (t.includes("webp")) return { mime: "image/webp", ext: "webp" };
  return { mime: "image/jpeg", ext: "jpg" };
}

export default function ImageCompressorPage() {
  const [files, setFiles] = useState<File[]>([]);
  const [format, setFormat] = useState<OutputFormat>("image/webp");
  const [quality, setQuality] = useState(80);
  const [resize, setResize] = useState<ResizePreset>("original");
  const [items, setItems] = useState<ConvertedItem[]>([]);
  const [busy, setBusy] = useState(false);
  const [zipping, setZipping] = useState(false);
  const [error, setError] = useState("");

  const itemsRef = useRef<ConvertedItem[]>([]);
  itemsRef.current = items;

  useEffect(() => {
    return () => {
      itemsRef.current.forEach((it) => URL.revokeObjectURL(it.previewUrl));
    };
  }, []);

  function clearOutputs() {
    itemsRef.current.forEach((it) => URL.revokeObjectURL(it.previewUrl));
    setItems([]);
  }

  async function processFiles(
    srcFiles: File[],
    outFmt: OutputFormat,
    qualPct: number,
    maxWSetting: ResizePreset,
  ) {
    if (srcFiles.length === 0) {
      clearOutputs();
      return;
    }
    setError("");
    setBusy(true);
    clearOutputs();
    const out: ConvertedItem[] = [];
    try {
      const maxWidth = maxWSetting === "original" ? Infinity : parseInt(maxWSetting, 10);
      for (let i = 0; i < srcFiles.length; i++) {
        const f = srcFiles[i];
        const img = await loadImg(f);
        const origW = img.naturalWidth || img.width;
        const origH = img.naturalHeight || img.height;
        const scale = origW > maxWidth ? maxWidth / origW : 1;
        const outW = Math.max(1, Math.round(origW * scale));
        const outH = Math.max(1, Math.round(origH * scale));

        const { mime, ext } = resolveMime(f, outFmt);
        const canvas = document.createElement("canvas");
        canvas.width = outW;
        canvas.height = outH;
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("Canvas unavailable");

        if (mime === "image/jpeg") {
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, outW, outH);
        }
        ctx.imageSmoothingEnabled = true;
        ctx.imageSmoothingQuality = "high";
        ctx.drawImage(img, 0, 0, outW, outH);

        const q = Math.max(0.1, Math.min(1, qualPct / 100));
        const blob = await new Promise<Blob>((resolve, reject) => {
          canvas.toBlob(
            (b) => (b ? resolve(b) : reject(new Error(`Failed to encode ${f.name}`))),
            mime,
            mime === "image/png" ? undefined : q,
          );
        });

        out.push({
          id: `${f.name}-${f.size}-${i}`,
          originalFile: f,
          origW,
          origH,
          outW,
          outH,
          outName: `${baseName(f.name)}.${ext}`,
          outBlob: blob,
          previewUrl: URL.createObjectURL(blob),
        });
      }
      setItems(out);
    } catch (e) {
      console.error(e);
      setError("Sorry, one or more images could not be processed. Please try JPG, PNG, WebP or BMP files.");
    } finally {
      setBusy(false);
    }
  }

  function addFiles(incoming: File[]) {
    const next = [...files, ...incoming];
    setFiles(next);
    processFiles(next, format, quality, resize);
  }

  function removeFile(idx: number) {
    const next = files.filter((_, i) => i !== idx);
    setFiles(next);
    processFiles(next, format, quality, resize);
  }

  function clearAll() {
    clearOutputs();
    setFiles([]);
    setError("");
  }

  async function downloadAllZip() {
    if (items.length === 0) return;
    if (items.length === 1) {
      downloadBlob(items[0].outBlob, items[0].outName);
      return;
    }
    setZipping(true);
    try {
      const JSZip = (await import("jszip")).default;
      const zip = new JSZip();
      const usedNames = new Map<string, number>();
      for (const it of items) {
        const count = usedNames.get(it.outName) || 0;
        usedNames.set(it.outName, count + 1);
        const uniqueName =
          count === 0
            ? it.outName
            : it.outName.replace(/(\.[^.]+)$/, `-${count + 1}$1`);
        zip.file(uniqueName, it.outBlob);
      }
      const zipBlob = await zip.generateAsync({ type: "blob" });
      downloadBlob(zipBlob, "compressed-images.zip");
    } catch (e) {
      console.error(e);
      setError("Could not create ZIP archive. Try downloading images individually.");
    } finally {
      setZipping(false);
    }
  }

  const totalOrig = items.reduce((s, it) => s + it.originalFile.size, 0);
  const totalOut = items.reduce((s, it) => s + it.outBlob.size, 0);
  const totalSavedPct = totalOrig > 0 ? Math.round(((totalOrig - totalOut) / totalOrig) * 100) : 0;

  return (
    <ToolLayout
      title="Image Compressor & Converter"
      description="Shrink image file sizes, resize large photos, and batch-convert between JPG, PNG, and WebP — instantly in your browser."
    >
      <Dropzone
        accept="image/*,.jpg,.jpeg,.png,.webp,.bmp"
        multiple
        showFiles={false}
        hint="Accepted: .jpg, .jpeg, .png, .webp, .bmp — upload one or multiple images"
        onFiles={addFiles}
      />

      {files.length > 0 && (
        <div className="mt-6 space-y-5">
          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="inline-flex items-center gap-1.5 text-sm font-semibold text-stone-800">
                <SlidersHorizontal className="w-4 h-4 text-orange-600" /> Compression &amp; Format Settings
              </span>
              <button
                type="button"
                onClick={clearAll}
                className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
              >
                <Trash2 className="w-3.5 h-3.5" /> Clear all
              </button>
            </div>

            <div className="grid gap-4 sm:grid-cols-3">
              <label className="text-xs text-stone-600 flex flex-col gap-1">
                Output format
                <select
                  value={format}
                  disabled={busy}
                  onChange={(e) => {
                    const next = e.target.value as OutputFormat;
                    setFormat(next);
                    processFiles(files, next, quality, resize);
                  }}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-2 text-sm text-stone-800"
                >
                  <option value="image/webp">WebP (smallest)</option>
                  <option value="image/jpeg">JPG (universal)</option>
                  <option value="image/png">PNG (lossless)</option>
                  <option value="keep">Keep original format</option>
                </select>
              </label>

              <label className="text-xs text-stone-600 flex flex-col gap-1">
                Max width
                <select
                  value={resize}
                  disabled={busy}
                  onChange={(e) => {
                    const next = e.target.value as ResizePreset;
                    setResize(next);
                    processFiles(files, format, quality, next);
                  }}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-2 text-sm text-stone-800"
                >
                  <option value="original">Keep original size</option>
                  <option value="1920">1920px (Full HD)</option>
                  <option value="1280">1280px (HD)</option>
                  <option value="800">800px (Web / Portal)</option>
                </select>
              </label>

              <label className="text-xs text-stone-600 flex flex-col gap-1">
                Quality ({quality}%){format === "image/png" ? " — lossless for PNG" : ""}
                <input
                  type="range"
                  min={25}
                  max={95}
                  step={5}
                  disabled={busy || format === "image/png"}
                  value={quality}
                  onChange={(e) => {
                    const next = Number(e.target.value);
                    setQuality(next);
                  }}
                  onMouseUp={() => processFiles(files, format, quality, resize)}
                  onTouchEnd={() => processFiles(files, format, quality, resize)}
                  onKeyUp={() => processFiles(files, format, quality, resize)}
                  className="mt-2 accent-orange-600 disabled:opacity-40"
                />
              </label>
            </div>
          </div>

          {busy && (
            <p className="flex items-center gap-2 text-orange-700 font-medium">
              <Loader2 className="w-5 h-5 animate-spin" /> Compressing images…
            </p>
          )}

          {items.length > 0 && !busy && (
            <div className="space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 px-4 py-3 text-emerald-900">
                <span className="text-sm font-medium">
                  {items.length} image{items.length !== 1 ? "s" : ""}:{" "}
                  <strong>{formatSize(totalOrig)}</strong> → <strong>{formatSize(totalOut)}</strong>
                  {totalSavedPct > 0 && (
                    <span className="ml-2 rounded-full bg-emerald-700 px-2.5 py-0.5 text-xs font-bold text-white">
                      {totalSavedPct}% smaller
                    </span>
                  )}
                </span>
                <button
                  type="button"
                  onClick={downloadAllZip}
                  disabled={zipping}
                  className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-4 py-2 text-sm font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
                >
                  {zipping ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : items.length > 1 ? (
                    <Archive className="w-4 h-4" />
                  ) : (
                    <Download className="w-4 h-4" />
                  )}
                  {items.length > 1 ? "Download all (ZIP)" : "Download image"}
                </button>
              </div>

              <ul className="space-y-2.5">
                {items.map((it, idx) => {
                  const pct = Math.round(((it.originalFile.size - it.outBlob.size) / Math.max(1, it.originalFile.size)) * 100);
                  return (
                    <li
                      key={it.id}
                      className="flex flex-wrap items-center gap-3 rounded-2xl border border-stone-200 bg-white p-3"
                    >
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      <img
                        src={it.previewUrl}
                        alt={it.outName}
                        className="w-12 h-12 shrink-0 rounded-lg object-cover border border-stone-200 bg-stone-50"
                      />
                      <div className="flex-1 min-w-0">
                        <p className="truncate text-sm font-semibold text-stone-900">{it.outName}</p>
                        <p className="text-xs text-stone-500">
                          {it.outW}×{it.outH} · {formatSize(it.originalFile.size)} →{" "}
                          <strong className="text-stone-700">{formatSize(it.outBlob.size)}</strong>
                          {pct > 0 ? (
                            <span className="ml-1.5 text-emerald-700 font-semibold">(-{pct}%)</span>
                          ) : pct < 0 ? (
                            <span className="ml-1.5 text-amber-700">(+{Math.abs(pct)}%)</span>
                          ) : null}
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() => downloadBlob(it.outBlob, it.outName)}
                        className="inline-flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3 py-1.5 text-xs font-semibold text-stone-700 hover:border-orange-400 hover:text-orange-700"
                      >
                        <Download className="w-3.5 h-3.5" /> Save
                      </button>
                      <button
                        type="button"
                        onClick={() => removeFile(idx)}
                        aria-label="Remove image"
                        className="p-1.5 rounded-lg text-red-500 hover:bg-red-50"
                      >
                        <X className="w-4 h-4" />
                      </button>
                    </li>
                  );
                })}
              </ul>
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
