"use client";

import { useState } from "react";
import { degrees, PDFDocument, rgb, StandardFonts } from "pdf-lib";
import { Download, Loader2, Stamp, Trash2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";
import { renderPdfThumbnails } from "@/lib/pdf-render";

type PageNumFormat = "n" | "page-n" | "n-of-total" | "page-n-of-total";
type PageNumPosition = "bottom-center" | "bottom-right" | "bottom-left" | "top-right" | "top-center";
type WatermarkLayout = "diagonal" | "tiled";

const COLOR_PRESETS: { id: string; label: string; hex: string; rgb: [number, number, number] }[] = [
  { id: "gray", label: "Gray", hex: "#57534E", rgb: [0.34, 0.325, 0.306] },
  { id: "red", label: "Red", hex: "#DC2626", rgb: [0.863, 0.149, 0.149] },
  { id: "navy", label: "Navy", hex: "#1E3A8A", rgb: [0.118, 0.227, 0.541] },
  { id: "orange", label: "Orange", hex: "#EA580C", rgb: [0.918, 0.345, 0.047] },
];

function formatNumberText(fmt: PageNumFormat, pageNum: number, total: number): string {
  switch (fmt) {
    case "n":
      return `${pageNum}`;
    case "page-n":
      return `Page ${pageNum}`;
    case "n-of-total":
      return `${pageNum} / ${total}`;
    case "page-n-of-total":
      return `Page ${pageNum} of ${total}`;
  }
}

export default function PdfWatermarkPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [previewThumb, setPreviewThumb] = useState<string>("");

  // Page number options
  const [enableNumbers, setEnableNumbers] = useState(true);
  const [numFormat, setNumFormat] = useState<PageNumFormat>("page-n-of-total");
  const [numPosition, setNumPosition] = useState<PageNumPosition>("bottom-center");
  const [numFontSize, setNumFontSize] = useState(10);
  const [skipFirstPage, setSkipFirstPage] = useState(false);

  // Watermark options
  const [enableWatermark, setEnableWatermark] = useState(true);
  const [watermarkText, setWatermarkText] = useState("CONFIDENTIAL");
  const [wmLayout, setWmLayout] = useState<WatermarkLayout>("diagonal");
  const [wmSize, setWmSize] = useState(46);
  const [wmOpacity, setWmOpacity] = useState(22); // percent
  const [wmColorId, setWmColorId] = useState("gray");

  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; pages: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  async function handleFile(f: File) {
    setError("");
    setDone(null);
    setLoading(true);
    try {
      const ab = await f.arrayBuffer();
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      const count = doc.getPageCount();
      if (count === 0) throw new Error("This PDF has no pages.");

      // Render Page 1 preview thumbnail
      const pdfjs = await import("pdfjs-dist");
      pdfjs.GlobalWorkerOptions.workerSrc = "/pdf.worker.min.js";
      const thumbs = await renderPdfThumbnails(ab, { maxWidth: 420 });

      setFile(f);
      setBuffer(ab);
      setPageCount(count);
      setPreviewThumb(thumbs[0]?.dataUrl || "");
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setPageCount(0);
      setPreviewThumb("");
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    } finally {
      setLoading(false);
    }
  }

  function clearFile() {
    setFile(null);
    setBuffer(null);
    setPageCount(0);
    setPreviewThumb("");
    setDone(null);
    setError("");
  }

  async function applyAndDownload() {
    if (!file || !buffer) return;
    if (!enableNumbers && (!enableWatermark || !watermarkText.trim())) {
      setError("Turn on Page Numbers or enter Watermark text before downloading.");
      return;
    }

    setError("");
    setDone(null);
    setBusy(true);
    try {
      const pdfDoc = await PDFDocument.load(buffer, { ignoreEncryption: true });
      const fontRegular = await pdfDoc.embedFont(StandardFonts.Helvetica);
      const fontBold = await pdfDoc.embedFont(StandardFonts.HelveticaBold);
      const pages = pdfDoc.getPages();
      const total = pages.length;
      const wmColor = COLOR_PRESETS.find((c) => c.id === wmColorId) || COLOR_PRESETS[0];
      const wmClean = watermarkText.trim();

      pages.forEach((page, idx) => {
        const { width, height } = page.getSize();
        const pageNum = idx + 1;

        if (enableWatermark && wmClean) {
          const op = Math.max(0.06, Math.min(0.85, wmOpacity / 100));
          const color = rgb(wmColor.rgb[0], wmColor.rgb[1], wmColor.rgb[2]);
          const textW = fontBold.widthOfTextAtSize(wmClean, wmSize);

          if (wmLayout === "diagonal") {
            const rad = (45 * Math.PI) / 180;
            const cx = width / 2;
            const cy = height / 2;
            const x = cx - (textW / 2) * Math.cos(rad) + (wmSize / 3) * Math.sin(rad);
            const y = cy - (textW / 2) * Math.sin(rad) - (wmSize / 3) * Math.cos(rad);
            page.drawText(wmClean, {
              x,
              y,
              size: wmSize,
              font: fontBold,
              color,
              opacity: op,
              rotate: degrees(45),
            });
          } else {
            const tileSize = Math.max(16, Math.round(wmSize * 0.65));
            const tw = fontBold.widthOfTextAtSize(wmClean, tileSize);
            const stepX = Math.max(tw + 60, 180);
            const stepY = Math.max(tileSize * 3.5, 130);
            for (let y = 40; y < height + 60; y += stepY) {
              for (let x = -40; x < width + 60; x += stepX) {
                page.drawText(wmClean, {
                  x,
                  y,
                  size: tileSize,
                  font: fontBold,
                  color,
                  opacity: op,
                  rotate: degrees(35),
                });
              }
            }
          }
        }

        if (enableNumbers && !(skipFirstPage && pageNum === 1)) {
          const label = formatNumberText(numFormat, pageNum, total);
          const tw = fontRegular.widthOfTextAtSize(label, numFontSize);
          const padX = 28;
          const padY = 20;

          let x = (width - tw) / 2;
          let y = padY;
          if (numPosition === "bottom-left") x = padX;
          else if (numPosition === "bottom-right") x = width - tw - padX;
          else if (numPosition === "top-center") {
            x = (width - tw) / 2;
            y = height - padY - numFontSize;
          } else if (numPosition === "top-right") {
            x = width - tw - padX;
            y = height - padY - numFontSize;
          }

          page.drawText(label, {
            x,
            y,
            size: numFontSize,
            font: fontRegular,
            color: rgb(0.28, 0.28, 0.28),
          });
        }
      });

      const bytes = new Uint8Array(await pdfDoc.save());
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
      const suffix = enableWatermark && enableNumbers ? "stamped" : enableWatermark ? "watermarked" : "numbered";
      const outName = `${baseName(file.name)}-${suffix}.pdf`;
      downloadBlob(blob, outName);
      setDone({ name: outName, pages: total, blob });
    } catch (e) {
      console.error(e);
      setError("Sorry, could not stamp this PDF. Please try another PDF file.");
    } finally {
      setBusy(false);
    }
  }

  const activeWmColor = COLOR_PRESETS.find((c) => c.id === wmColorId) || COLOR_PRESETS[0];
  const sampleNumLabel = formatNumberText(numFormat, 1, Math.max(1, pageCount));

  return (
    <ToolLayout
      title="Page Numbers & Watermark"
      description="Stamp Page 1 of N numbering and/or a custom diagonal or tiled watermark onto any PDF — lossless vector output."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        showFiles={false}
        hint="Accepted: .pdf files"
        onFiles={(files) => handleFile(files[0])}
      />

      {loading && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Loading PDF preview…
        </p>
      )}

      {file && buffer && !loading && (
        <div className="mt-6 grid gap-6 lg:grid-cols-[1.1fr_0.9fr] items-start">
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
              <div className="min-w-0">
                <p className="truncate font-semibold text-stone-900">{file.name}</p>
                <p className="text-xs text-stone-500">
                  {pageCount} page{pageCount !== 1 ? "s" : ""} · {formatSize(file.size)}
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

            {/* Page numbers settings */}
            <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-3">
              <label className="flex items-center justify-between cursor-pointer">
                <span className="font-semibold text-stone-900 text-sm">Add Page Numbers</span>
                <input
                  type="checkbox"
                  checked={enableNumbers}
                  onChange={(e) => {
                    setEnableNumbers(e.target.checked);
                    setDone(null);
                  }}
                  className="h-4 w-4 accent-orange-600"
                />
              </label>

              {enableNumbers && (
                <div className="grid gap-3 sm:grid-cols-2 pt-1">
                  <label className="text-xs text-stone-600 flex flex-col gap-1">
                    Format
                    <select
                      value={numFormat}
                      onChange={(e) => setNumFormat(e.target.value as PageNumFormat)}
                      className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                    >
                      <option value="page-n-of-total">Page 1 of {pageCount}</option>
                      <option value="n-of-total">1 / {pageCount}</option>
                      <option value="page-n">Page 1</option>
                      <option value="n">1</option>
                    </select>
                  </label>
                  <label className="text-xs text-stone-600 flex flex-col gap-1">
                    Position
                    <select
                      value={numPosition}
                      onChange={(e) => setNumPosition(e.target.value as PageNumPosition)}
                      className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                    >
                      <option value="bottom-center">Bottom Center</option>
                      <option value="bottom-right">Bottom Right</option>
                      <option value="bottom-left">Bottom Left</option>
                      <option value="top-center">Top Center</option>
                      <option value="top-right">Top Right</option>
                    </select>
                  </label>
                  <label className="text-xs text-stone-600 flex flex-col gap-1">
                    Font size ({numFontSize}pt)
                    <input
                      type="range"
                      min={8}
                      max={14}
                      value={numFontSize}
                      onChange={(e) => setNumFontSize(Number(e.target.value))}
                      className="accent-orange-600"
                    />
                  </label>
                  <label className="flex items-center gap-2 text-xs text-stone-700 self-end pb-1 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={skipFirstPage}
                      onChange={(e) => setSkipFirstPage(e.target.checked)}
                      className="accent-orange-600"
                    />
                    Skip cover page (Page 1)
                  </label>
                </div>
              )}
            </div>

            {/* Watermark settings */}
            <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-3">
              <label className="flex items-center justify-between cursor-pointer">
                <span className="font-semibold text-stone-900 text-sm">Add Text Watermark</span>
                <input
                  type="checkbox"
                  checked={enableWatermark}
                  onChange={(e) => {
                    setEnableWatermark(e.target.checked);
                    setDone(null);
                  }}
                  className="h-4 w-4 accent-orange-600"
                />
              </label>

              {enableWatermark && (
                <div className="space-y-3 pt-1">
                  <input
                    type="text"
                    value={watermarkText}
                    onChange={(e) => setWatermarkText(e.target.value)}
                    placeholder="e.g. CONFIDENTIAL, DRAFT, DO NOT COPY"
                    className="w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                  />
                  <div className="grid gap-3 sm:grid-cols-2">
                    <label className="text-xs text-stone-600 flex flex-col gap-1">
                      Style
                      <select
                        value={wmLayout}
                        onChange={(e) => setWmLayout(e.target.value as WatermarkLayout)}
                        className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                      >
                        <option value="diagonal">Center diagonal</option>
                        <option value="tiled">Repeated tiled grid</option>
                      </select>
                    </label>
                    <div className="text-xs text-stone-600 flex flex-col gap-1">
                      <span>Color</span>
                      <div className="flex items-center gap-2 pt-1">
                        {COLOR_PRESETS.map((c) => (
                          <button
                            key={c.id}
                            type="button"
                            onClick={() => setWmColorId(c.id)}
                            title={c.label}
                            style={{ backgroundColor: c.hex }}
                            className={`w-6 h-6 rounded-full border-2 ${
                              wmColorId === c.id ? "border-stone-900 scale-110" : "border-white ring-1 ring-stone-300"
                            }`}
                          />
                        ))}
                      </div>
                    </div>
                    <label className="text-xs text-stone-600 flex flex-col gap-1">
                      Size ({wmSize}pt)
                      <input
                        type="range"
                        min={24}
                        max={72}
                        value={wmSize}
                        onChange={(e) => setWmSize(Number(e.target.value))}
                        className="accent-orange-600"
                      />
                    </label>
                    <label className="text-xs text-stone-600 flex flex-col gap-1">
                      Opacity ({wmOpacity}%)
                      <input
                        type="range"
                        min={10}
                        max={65}
                        value={wmOpacity}
                        onChange={(e) => setWmOpacity(Number(e.target.value))}
                        className="accent-orange-600"
                      />
                    </label>
                  </div>
                </div>
              )}
            </div>

            <button
              type="button"
              onClick={applyAndDownload}
              disabled={busy}
              className="inline-flex items-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
            >
              {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Stamp className="w-5 h-5" />}
              {busy ? "Stamping PDF…" : "Apply & Download PDF"}
            </button>

            {done && (
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3 text-sm">
                <span className="flex items-center gap-2">
                  <Download className="w-5 h-5 shrink-0" />
                  Done! Stamped {done.pages} page{done.pages !== 1 ? "s" : ""} → <strong>{done.name}</strong>.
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
          </div>

          {/* Live visual preview of Page 1 */}
          <div className="rounded-2xl border border-stone-200 bg-white p-4">
            <p className="text-xs font-semibold text-stone-500 mb-2">Live preview (Page 1)</p>
            <div className="relative w-full overflow-hidden rounded-xl border border-stone-200 bg-stone-50 select-none">
              {previewThumb && (
                // eslint-disable-next-line @next/next/no-img-element
                <img src={previewThumb} alt="Page 1 preview" className="w-full h-auto block" />
              )}

              {enableWatermark && watermarkText.trim() && (
                <div className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden">
                  {wmLayout === "diagonal" ? (
                    <span
                      style={{
                        color: activeWmColor.hex,
                        opacity: wmOpacity / 100,
                        fontSize: `${Math.max(14, Math.round(wmSize * 0.55))}px`,
                        transform: "rotate(-45deg)",
                      }}
                      className="font-extrabold tracking-wide whitespace-nowrap"
                    >
                      {watermarkText.trim()}
                    </span>
                  ) : (
                    <div
                      className="grid grid-cols-2 gap-12 -rotate-[35deg]"
                      style={{ color: activeWmColor.hex, opacity: wmOpacity / 100 }}
                    >
                      {Array.from({ length: 6 }).map((_, i) => (
                        <span
                          key={i}
                          style={{ fontSize: `${Math.max(11, Math.round(wmSize * 0.36))}px` }}
                          className="font-bold whitespace-nowrap"
                        >
                          {watermarkText.trim()}
                        </span>
                      ))}
                    </div>
                  )}
                </div>
              )}

              {enableNumbers && !skipFirstPage && (
                <div
                  className={`pointer-events-none absolute px-3 py-1.5 text-[11px] font-medium text-stone-700 ${
                    numPosition === "bottom-center"
                      ? "bottom-1 inset-x-0 text-center"
                      : numPosition === "bottom-right"
                        ? "bottom-1 right-1"
                        : numPosition === "bottom-left"
                          ? "bottom-1 left-1"
                          : numPosition === "top-center"
                            ? "top-1 inset-x-0 text-center"
                            : "top-1 right-1"
                  }`}
                >
                  {sampleNumLabel}
                </div>
              )}
            </div>
          </div>
        </div>
      )}

      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3 text-sm">{error}</p>
      )}
    </ToolLayout>
  );
}
