"use client";

import { useEffect, useRef, useState } from "react";
import { PDFDocument } from "pdf-lib";
import { Archive, Download, Image as ImageIcon, Loader2, Trash2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";
import {
  parsePageRanges,
  renderPdfPagesToImages,
  type RenderedPdfImage,
} from "@/lib/pdf-render";

type ImageFormat = "jpeg" | "png";
type ScalePreset = 1.5 | 2 | 3;

export default function PdfToJpgPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [totalPages, setTotalPages] = useState(0);
  const [format, setFormat] = useState<ImageFormat>("jpeg");
  const [scale, setScale] = useState<ScalePreset>(2);
  const [pageScope, setPageScope] = useState<"all" | "custom">("all");
  const [trimBorders, setTrimBorders] = useState(false);
  const [rangeText, setRangeText] = useState("");
  const [images, setImages] = useState<RenderedPdfImage[]>([]);
  const [busy, setBusy] = useState(false);
  const [progressText, setProgressText] = useState("");
  const [zipping, setZipping] = useState(false);
  const [error, setError] = useState("");

  const imagesRef = useRef<RenderedPdfImage[]>([]);
  imagesRef.current = images;

  useEffect(() => {
    return () => {
      imagesRef.current.forEach((im) => URL.revokeObjectURL(im.url));
    };
  }, []);

  function clearImages() {
    imagesRef.current.forEach((im) => URL.revokeObjectURL(im.url));
    setImages([]);
  }

  async function handleFile(f: File) {
    setError("");
    clearImages();
    try {
      const ab = await f.arrayBuffer();
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      const count = doc.getPageCount();
      if (count === 0) throw new Error("This PDF has no pages.");
      setFile(f);
      setBuffer(ab);
      setTotalPages(count);
      setRangeText(count === 1 ? "1" : `1-${count}`);
      // Immediately render pages with default settings for a smooth one-step feel
      await convertPages(ab, count, format, scale, "all", `1-${count}`, trimBorders);
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setTotalPages(0);
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    }
  }

  async function convertPages(
    srcBuffer: ArrayBuffer,
    pageCount: number,
    imgFmt: ImageFormat,
    resScale: ScalePreset,
    scope: "all" | "custom",
    customRange: string,
    trim: boolean,
  ) {
    setError("");
    clearImages();

    let targetPages: number[];
    if (scope === "all") {
      targetPages = Array.from({ length: pageCount }, (_, i) => i + 1);
    } else {
      const parsed = parsePageRanges(customRange, pageCount);
      if (parsed.error || parsed.uniquePages.length === 0) {
        setError(parsed.error || "Enter valid page numbers (e.g. 1-3, 5).");
        return;
      }
      targetPages = parsed.uniquePages;
    }

    setBusy(true);
    setProgressText(`Rendering page 1 of ${targetPages.length}…`);
    try {
      const rendered = await renderPdfPagesToImages(srcBuffer, {
        pageNumbers: targetPages,
        scale: resScale,
        format: imgFmt,
        jpegQuality: 0.92,
        trimWhiteBorders: trim,
        onProgress: (d, t) => setProgressText(`Rendering page ${d} of ${t}…`),
      });
      setImages(rendered);
    } catch (e) {
      console.error(e);
      setError("Sorry, one or more PDF pages could not be rendered as images.");
    } finally {
      setBusy(false);
      setProgressText("");
    }
  }

  async function downloadAllZip() {
    if (!file || images.length === 0) return;
    const ext = format === "png" ? "png" : "jpg";
    const stem = baseName(file.name);
    if (images.length === 1) {
      downloadBlob(images[0].blob, `${stem}-page-${images[0].pageNumber}.${ext}`);
      return;
    }
    setZipping(true);
    try {
      const JSZip = (await import("jszip")).default;
      const zip = new JSZip();
      for (const img of images) {
        zip.file(`${stem}-page-${img.pageNumber}.${ext}`, img.blob);
      }
      const zipBlob = await zip.generateAsync({ type: "blob" });
      downloadBlob(zipBlob, `${stem}-${ext}.zip`);
    } catch (e) {
      console.error(e);
      setError("Could not package images into a ZIP file. Try downloading individual pages.");
    } finally {
      setZipping(false);
    }
  }

  function clearAll() {
    clearImages();
    setFile(null);
    setBuffer(null);
    setTotalPages(0);
    setRangeText("");
    setError("");
  }

  const ext = format === "png" ? "png" : "jpg";

  return (
    <ToolLayout
      title="PDF to JPG / PNG"
      description="Convert PDF pages into crisp high-resolution JPG or PNG images. Download individual pages or grab all of them in one ZIP."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        showFiles={false}
        hint="Accepted: .pdf files"
        onFiles={(files) => handleFile(files[0])}
      />

      {file && buffer && totalPages > 0 && (
        <div className="mt-6 space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
            <div className="min-w-0">
              <p className="truncate font-semibold text-stone-900">{file.name}</p>
              <p className="text-xs text-stone-500">
                {totalPages} page{totalPages !== 1 ? "s" : ""} · {formatSize(file.size)}
              </p>
            </div>
            <button
              type="button"
              onClick={clearAll}
              className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
            >
              <Trash2 className="w-3.5 h-3.5" /> Remove
            </button>
          </div>

          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-4">
            <div className="flex flex-wrap items-center gap-4">
              <label className="text-sm text-stone-700 flex items-center gap-2">
                Format:
                <select
                  value={format}
                  disabled={busy}
                  onChange={(e) => {
                    const next = e.target.value as ImageFormat;
                    setFormat(next);
                    convertPages(buffer, totalPages, next, scale, pageScope, rangeText, trimBorders);
                  }}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value="jpeg">JPG (smaller files)</option>
                  <option value="png">PNG (lossless crisp)</option>
                </select>
              </label>

              <label className="text-sm text-stone-700 flex items-center gap-2">
                Quality:
                <select
                  value={scale}
                  disabled={busy}
                  onChange={(e) => {
                    const next = Number(e.target.value) as ScalePreset;
                    setScale(next);
                    convertPages(buffer, totalPages, format, next, pageScope, rangeText, trimBorders);
                  }}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value={1.5}>Standard (1.5×)</option>
                  <option value={2}>High (2× — Recommended)</option>
                  <option value={3}>Ultra (3× — Print crisp)</option>
                </select>
              </label>

              <label className="text-sm text-stone-700 flex items-center gap-2">
                Pages:
                <select
                  value={pageScope}
                  disabled={busy}
                  onChange={(e) => {
                    const next = e.target.value as "all" | "custom";
                    setPageScope(next);
                    if (next === "all") {
                      convertPages(buffer, totalPages, format, scale, "all", rangeText, trimBorders);
                    }
                  }}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value="all">All pages (1–{totalPages})</option>
                  <option value="custom">Custom range…</option>
                </select>
              </label>

              <label className="text-sm text-stone-700 flex items-center gap-2 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={trimBorders}
                  disabled={busy}
                  onChange={(e) => {
                    const next = e.target.checked;
                    setTrimBorders(next);
                    convertPages(buffer, totalPages, format, scale, pageScope, rangeText, next);
                  }}
                  className="rounded border-stone-300 text-orange-600 focus:ring-orange-500"
                />
                Trim white borders
              </label>
            </div>

            {pageScope === "custom" && (
              <div className="flex flex-wrap items-center gap-2">
                <input
                  type="text"
                  value={rangeText}
                  onChange={(e) => setRangeText(e.target.value)}
                  placeholder="e.g. 1-2, 4"
                  className="flex-1 min-w-[180px] rounded-xl border border-stone-300 bg-white px-3 py-2 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                />
                <button
                  type="button"
                  disabled={busy}
                  onClick={() => convertPages(buffer, totalPages, format, scale, "custom", rangeText, trimBorders)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-stone-900 px-4 py-2 text-sm font-medium text-white hover:bg-stone-800 disabled:opacity-60"
                >
                  <ImageIcon className="w-4 h-4" /> Render pages
                </button>
              </div>
            )}
          </div>

          {busy && (
            <p className="flex items-center gap-2 text-orange-700 font-medium">
              <Loader2 className="w-5 h-5 animate-spin" /> {progressText || "Rendering images…"}
            </p>
          )}

          {error && (
            <p className="rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3 text-sm">{error}</p>
          )}

          {images.length > 0 && !busy && (
            <div className="space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <span className="text-sm font-semibold text-stone-700">
                  {images.length} {ext.toUpperCase()} image{images.length !== 1 ? "s" : ""} ready
                </span>
                <button
                  type="button"
                  onClick={downloadAllZip}
                  disabled={zipping}
                  className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-5 py-2.5 text-sm font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
                >
                  {zipping ? (
                    <Loader2 className="w-4 h-4 animate-spin" />
                  ) : images.length > 1 ? (
                    <Archive className="w-4 h-4" />
                  ) : (
                    <Download className="w-4 h-4" />
                  )}
                  {images.length > 1
                    ? zipping
                      ? "Creating ZIP…"
                      : `Download all (${images.length} ${ext.toUpperCase()}s as ZIP)`
                    : `Download ${ext.toUpperCase()}`}
                </button>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-4">
                {images.map((img) => (
                  <div
                    key={img.pageNumber}
                    className="rounded-2xl border border-stone-200 bg-white p-3 flex flex-col shadow-sm"
                  >
                    <div className="aspect-[3/4] w-full rounded-xl bg-stone-100 overflow-hidden flex items-center justify-center border border-stone-200">
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      <img
                        src={img.url}
                        alt={`Page ${img.pageNumber}`}
                        className="max-h-full max-w-full object-contain"
                      />
                    </div>
                    <div className="mt-3 flex items-center justify-between gap-2">
                      <div>
                        <p className="text-sm font-semibold text-stone-800">Page {img.pageNumber}</p>
                        <p className="text-xs text-stone-400">
                          {img.width}×{img.height} · {formatSize(img.blob.size)}
                        </p>
                      </div>
                      <button
                        type="button"
                        onClick={() =>
                          downloadBlob(img.blob, `${baseName(file.name)}-page-${img.pageNumber}.${ext}`)
                        }
                        className="inline-flex items-center gap-1.5 rounded-lg border border-stone-300 bg-white px-3 py-1.5 text-xs font-semibold text-stone-700 hover:border-orange-400 hover:text-orange-700"
                      >
                        <Download className="w-3.5 h-3.5" /> {ext.toUpperCase()}
                      </button>
                    </div>
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      )}

      {!file && error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
