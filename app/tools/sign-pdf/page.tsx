"use client";

import { useEffect, useRef, useState } from "react";
import { PDFDocument, rgb, StandardFonts } from "pdf-lib";
import { ChevronLeft, ChevronRight, Download, Eraser, Loader2, PenTool, Trash2, Upload } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";
import { renderPdfThumbnails, type PdfPageThumb } from "@/lib/pdf-render";

type SigMode = "draw" | "type" | "upload";

const INK_COLORS = [
  { id: "navy", label: "Navy ink", hex: "#1B3A6B" },
  { id: "black", label: "Black ink", hex: "#111111" },
  { id: "blue", label: "Blue ink", hex: "#1D4ED8" },
];

function renderTypedSignatureDataUrl(text: string, colorHex: string): string {
  const clean = text.trim();
  if (!clean) return "";
  const canvas = document.createElement("canvas");
  canvas.width = 720;
  canvas.height = 220;
  const ctx = canvas.getContext("2d");
  if (!ctx) return "";
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  ctx.fillStyle = colorHex;
  ctx.font = 'italic 84px "Brush Script MT", "Segoe Script", "Lucida Handwriting", Georgia, cursive';
  ctx.textBaseline = "middle";
  ctx.textAlign = "center";
  // Auto-fit long names cleanly
  const measured = ctx.measureText(clean).width;
  if (measured > 650) {
    const shrunk = Math.max(36, Math.floor((84 * 650) / measured));
    ctx.font = `italic ${shrunk}px "Brush Script MT", "Segoe Script", "Lucida Handwriting", Georgia, cursive`;
  }
  ctx.fillText(clean, canvas.width / 2, canvas.height / 2 + 6);
  return canvas.toDataURL("image/png");
}

function cropTransparentCanvas(src: HTMLCanvasElement): string {
  const w = src.width;
  const h = src.height;
  const ctx = src.getContext("2d", { willReadFrequently: true });
  if (!ctx) return "";
  const d = ctx.getImageData(0, 0, w, h).data;
  let minX = w;
  let minY = h;
  let maxX = -1;
  let maxY = -1;
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      if (d[(y * w + x) * 4 + 3] > 10) {
        if (x < minX) minX = x;
        if (x > maxX) maxX = x;
        if (y < minY) minY = y;
        if (y > maxY) maxY = y;
      }
    }
  }
  if (maxX < 0) return "";
  const pad = 10;
  const x0 = Math.max(0, minX - pad);
  const y0 = Math.max(0, minY - pad);
  const cw = Math.min(w - x0, maxX - minX + pad * 2 + 1);
  const ch = Math.min(h - y0, maxY - minY + pad * 2 + 1);
  const out = document.createElement("canvas");
  out.width = cw;
  out.height = ch;
  const oCtx = out.getContext("2d");
  if (!oCtx) return "";
  oCtx.drawImage(src, x0, y0, cw, ch, 0, 0, cw, ch);
  return out.toDataURL("image/png");
}

export default function SignPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [buffer, setBuffer] = useState<ArrayBuffer | null>(null);
  const [thumbs, setThumbs] = useState<PdfPageThumb[]>([]);
  const [activePage, setActivePage] = useState(1); // 1-based

  // Signature creation
  const [sigMode, setSigMode] = useState<SigMode>("draw");
  const [inkColor, setInkColor] = useState(INK_COLORS[0].hex);
  const [typedName, setTypedName] = useState("Ghani Khan");
  const [sigDataUrl, setSigDataUrl] = useState("");

  // Placement in normalized page coordinates (0..1 from top-left)
  const [posX, setPosX] = useState(0.72);
  const [posY, setPosY] = useState(0.84);
  const [sigWidthPct, setSigWidthPct] = useState(24); // % of page width
  const [includeDate, setIncludeDate] = useState(false);

  const [loading, setLoading] = useState(false);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; blob: Blob } | null>(null);
  const [error, setError] = useState("");

  const padRef = useRef<HTMLCanvasElement>(null);
  const drawingRef = useRef(false);
  const pageBoxRef = useRef<HTMLDivElement>(null);

  // Sync typed signature automatically when in "type" mode
  useEffect(() => {
    if (sigMode === "type") {
      setSigDataUrl(renderTypedSignatureDataUrl(typedName, inkColor));
    }
  }, [sigMode, typedName, inkColor]);

  async function handlePdf(f: File) {
    setError("");
    setDone(null);
    setLoading(true);
    setThumbs([]);
    try {
      const ab = await f.arrayBuffer();
      const doc = await PDFDocument.load(ab, { ignoreEncryption: true });
      const count = doc.getPageCount();
      if (count === 0) throw new Error("This PDF has no pages.");
      const rendered = await renderPdfThumbnails(ab, { maxWidth: 640 });
      setFile(f);
      setBuffer(ab);
      setThumbs(rendered);
      // Default to last page (where signatures usually go), or page 1
      setActivePage(rendered.length);
    } catch (e) {
      console.error(e);
      setFile(null);
      setBuffer(null);
      setThumbs([]);
      setError("Could not read this PDF. Please make sure it is a valid, unlocked PDF file.");
    } finally {
      setLoading(false);
    }
  }

  function padPoint(e: React.PointerEvent<HTMLCanvasElement>): { x: number; y: number } {
    const canvas = padRef.current!;
    const rect = canvas.getBoundingClientRect();
    return {
      x: ((e.clientX - rect.left) / rect.width) * canvas.width,
      y: ((e.clientY - rect.top) / rect.height) * canvas.height,
    };
  }

  function startDraw(e: React.PointerEvent<HTMLCanvasElement>) {
    const canvas = padRef.current;
    if (!canvas) return;
    canvas.setPointerCapture(e.pointerId);
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    drawingRef.current = true;
    const pt = padPoint(e);
    ctx.strokeStyle = inkColor;
    ctx.lineWidth = 4;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(pt.x, pt.y);
    ctx.lineTo(pt.x + 0.1, pt.y + 0.1);
    ctx.stroke();
  }

  function moveDraw(e: React.PointerEvent<HTMLCanvasElement>) {
    if (!drawingRef.current || !padRef.current) return;
    const ctx = padRef.current.getContext("2d");
    if (!ctx) return;
    const pt = padPoint(e);
    ctx.lineTo(pt.x, pt.y);
    ctx.stroke();
  }

  function endDraw() {
    if (!drawingRef.current || !padRef.current) return;
    drawingRef.current = false;
    setSigDataUrl(cropTransparentCanvas(padRef.current));
    setDone(null);
  }

  function clearPad() {
    const canvas = padRef.current;
    if (canvas) {
      const ctx = canvas.getContext("2d");
      ctx?.clearRect(0, 0, canvas.width, canvas.height);
    }
    setSigDataUrl("");
    setDone(null);
  }

  async function handleSignatureUpload(e: React.ChangeEvent<HTMLInputElement>) {
    const f = e.target.files?.[0];
    if (!f) return;
    const url = URL.createObjectURL(f);
    try {
      const img = await new Promise<HTMLImageElement>((resolve, reject) => {
        const el = new Image();
        el.onload = () => resolve(el);
        el.onerror = () => reject(new Error("Could not load signature image"));
        el.src = url;
      });
      const canvas = document.createElement("canvas");
      canvas.width = img.naturalWidth || img.width;
      canvas.height = img.naturalHeight || img.height;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;
      ctx.drawImage(img, 0, 0);
      setSigDataUrl(canvas.toDataURL("image/png"));
      setDone(null);
    } catch {
      setError("Could not read that signature image. Please try a PNG or JPG.");
    } finally {
      URL.revokeObjectURL(url);
    }
  }

  function handlePageClick(e: React.MouseEvent<HTMLDivElement>) {
    const box = pageBoxRef.current;
    if (!box) return;
    const rect = box.getBoundingClientRect();
    const nx = Math.max(0.08, Math.min(0.92, (e.clientX - rect.left) / rect.width));
    const ny = Math.max(0.06, Math.min(0.94, (e.clientY - rect.top) / rect.height));
    setPosX(nx);
    setPosY(ny);
    setDone(null);
  }

  async function downloadSignedPdf() {
    if (!file || !buffer) return;
    if (!sigDataUrl) {
      setError("Please draw, type, or upload your signature first.");
      return;
    }
    setError("");
    setDone(null);
    setBusy(true);
    try {
      const pdfDoc = await PDFDocument.load(buffer, { ignoreEncryption: true });
      const page = pdfDoc.getPage(Math.max(0, Math.min(pdfDoc.getPageCount() - 1, activePage - 1)));
      const { width, height } = page.getSize();

      const pngBytes = await (await fetch(sigDataUrl)).arrayBuffer();
      const embedded = await pdfDoc.embedPng(pngBytes);
      const drawW = (sigWidthPct / 100) * width;
      const drawH = (embedded.height / Math.max(1, embedded.width)) * drawW;

      // Convert normalized top-left click (posX, posY) to PDF bottom-left coordinates
      const x = Math.max(8, Math.min(width - drawW - 8, posX * width - drawW / 2));
      const y = Math.max(includeDate ? 20 : 8, Math.min(height - drawH - 8, (1 - posY) * height - drawH / 2));

      page.drawImage(embedded, { x, y, width: drawW, height: drawH });

      if (includeDate) {
        const font = await pdfDoc.embedFont(StandardFonts.Helvetica);
        const dateStr = new Date().toLocaleDateString("en-GB", {
          day: "2-digit",
          month: "short",
          year: "numeric",
        });
        const label = `Signed: ${dateStr}`;
        const labelW = font.widthOfTextAtSize(label, 8.5);
        page.drawText(label, {
          x: x + Math.max(0, (drawW - labelW) / 2),
          y: Math.max(6, y - 12),
          size: 8.5,
          font,
          color: rgb(0.32, 0.32, 0.32),
        });
      }

      const bytes = new Uint8Array(await pdfDoc.save());
      const blob = new Blob([bytes.buffer as ArrayBuffer], { type: "application/pdf" });
      const outName = `${baseName(file.name)}-signed.pdf`;
      downloadBlob(blob, outName);
      setDone({ name: outName, blob });
    } catch (e) {
      console.error(e);
      setError("Sorry, the signature could not be added to this PDF.");
    } finally {
      setBusy(false);
    }
  }

  function clearAll() {
    setFile(null);
    setBuffer(null);
    setThumbs([]);
    setActivePage(1);
    setDone(null);
    setError("");
  }

  const currentThumb = thumbs[activePage - 1];

  return (
    <ToolLayout
      title="Sign PDF"
      description="Draw, type, or upload your signature, click anywhere on the PDF page to place it, and download a lossless signed PDF."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        showFiles={false}
        hint="Accepted: .pdf files"
        onFiles={(files) => handlePdf(files[0])}
      />

      {loading && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Loading PDF pages…
        </p>
      )}

      {file && thumbs.length > 0 && !loading && (
        <div className="mt-6 grid gap-6 lg:grid-cols-[0.95fr_1.05fr] items-start">
          {/* Left column: signature creator & controls */}
          <div className="space-y-4">
            <div className="flex items-center justify-between gap-3 rounded-2xl border border-stone-200 bg-white p-4">
              <div className="min-w-0">
                <p className="truncate font-semibold text-stone-900">{file.name}</p>
                <p className="text-xs text-stone-500">
                  {thumbs.length} page{thumbs.length !== 1 ? "s" : ""} · {formatSize(file.size)}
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
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex gap-1.5">
                  {[
                    { id: "draw" as SigMode, label: "Draw" },
                    { id: "type" as SigMode, label: "Type" },
                    { id: "upload" as SigMode, label: "Upload" },
                  ].map((m) => (
                    <button
                      key={m.id}
                      type="button"
                      onClick={() => {
                        setSigMode(m.id);
                        setDone(null);
                      }}
                      className={`rounded-lg px-3 py-1.5 text-xs font-semibold ${
                        sigMode === m.id
                          ? "bg-orange-600 text-white"
                          : "bg-stone-100 text-stone-700 hover:bg-stone-200"
                      }`}
                    >
                      {m.label}
                    </button>
                  ))}
                </div>

                {sigMode !== "upload" && (
                  <div className="flex items-center gap-1.5">
                    {INK_COLORS.map((c) => (
                      <button
                        key={c.id}
                        type="button"
                        title={c.label}
                        onClick={() => setInkColor(c.hex)}
                        style={{ backgroundColor: c.hex }}
                        className={`w-5 h-5 rounded-full border-2 ${
                          inkColor === c.hex ? "border-orange-500 scale-110" : "border-white ring-1 ring-stone-300"
                        }`}
                      />
                    ))}
                  </div>
                )}
              </div>

              {sigMode === "draw" && (
                <div className="space-y-2">
                  <canvas
                    ref={padRef}
                    width={520}
                    height={160}
                    onPointerDown={startDraw}
                    onPointerMove={moveDraw}
                    onPointerUp={endDraw}
                    onPointerCancel={endDraw}
                    className="w-full h-36 rounded-xl border-2 border-dashed border-stone-300 bg-stone-50 cursor-crosshair touch-none"
                  />
                  <div className="flex items-center justify-between text-xs text-stone-500">
                    <span>Draw your signature above</span>
                    <button
                      type="button"
                      onClick={clearPad}
                      className="inline-flex items-center gap-1 text-stone-600 hover:text-stone-900 font-medium"
                    >
                      <Eraser className="w-3.5 h-3.5" /> Clear pad
                    </button>
                  </div>
                </div>
              )}

              {sigMode === "type" && (
                <div className="space-y-2">
                  <input
                    type="text"
                    value={typedName}
                    onChange={(e) => setTypedName(e.target.value)}
                    placeholder="Type your name…"
                    className="w-full rounded-xl border border-stone-300 px-3 py-2 text-sm text-stone-900 focus:outline-none focus:ring-2 focus:ring-orange-500"
                  />
                  {sigDataUrl && (
                    <div className="rounded-xl border border-stone-200 bg-stone-50 p-2 flex items-center justify-center h-24">
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      <img src={sigDataUrl} alt="Typed signature preview" className="max-h-full object-contain" />
                    </div>
                  )}
                </div>
              )}

              {sigMode === "upload" && (
                <div className="space-y-2">
                  <label className="flex items-center justify-center gap-2 rounded-xl border-2 border-dashed border-stone-300 bg-stone-50 px-4 py-6 text-sm text-stone-600 hover:border-orange-400 cursor-pointer">
                    <Upload className="w-4 h-4 text-orange-600" />
                    <span>Choose a signature image (PNG / JPG)</span>
                    <input
                      type="file"
                      accept="image/*"
                      onChange={handleSignatureUpload}
                      className="hidden"
                    />
                  </label>
                  {sigDataUrl && (
                    <div className="rounded-xl border border-stone-200 bg-stone-50 p-2 flex items-center justify-center h-24">
                      {/* eslint-disable-next-line @next/next/no-img-element */}
                      <img src={sigDataUrl} alt="Uploaded signature" className="max-h-full object-contain" />
                    </div>
                  )}
                </div>
              )}

              <div className="pt-2 border-t border-stone-100 space-y-3">
                <label className="text-xs text-stone-600 flex flex-col gap-1">
                  Signature size ({sigWidthPct}% of page width)
                  <input
                    type="range"
                    min={10}
                    max={45}
                    value={sigWidthPct}
                    onChange={(e) => setSigWidthPct(Number(e.target.value))}
                    className="accent-orange-600"
                  />
                </label>
                <label className="flex items-center gap-2 text-xs text-stone-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={includeDate}
                    onChange={(e) => setIncludeDate(e.target.checked)}
                    className="accent-orange-600"
                  />
                  Add today&apos;s date below signature
                </label>
              </div>
            </div>

            <button
              type="button"
              onClick={downloadSignedPdf}
              disabled={busy || !sigDataUrl}
              className="w-full inline-flex items-center justify-center gap-2 rounded-xl bg-orange-600 px-5 py-3 font-semibold text-white shadow-sm hover:bg-orange-700 disabled:opacity-60"
            >
              {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <PenTool className="w-5 h-5" />}
              {busy ? "Signing PDF…" : `Download Signed PDF (Page ${activePage})`}
            </button>

            {done && (
              <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3 text-sm">
                <span className="flex items-center gap-2">
                  <Download className="w-5 h-5 shrink-0" />
                  Done! Saved <strong>{done.name}</strong>.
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

          {/* Right column: interactive PDF page placement preview */}
          <div className="rounded-2xl border border-stone-200 bg-white p-4 space-y-3">
            <div className="flex items-center justify-between gap-2">
              <p className="text-xs font-semibold text-stone-600">
                Click anywhere on the page to place signature
              </p>
              {thumbs.length > 1 && (
                <div className="flex items-center gap-1.5 text-xs">
                  <button
                    type="button"
                    disabled={activePage <= 1}
                    onClick={() => setActivePage((p) => Math.max(1, p - 1))}
                    className="p-1 rounded-lg border border-stone-300 hover:bg-stone-50 disabled:opacity-30"
                  >
                    <ChevronLeft className="w-4 h-4" />
                  </button>
                  <span className="font-medium text-stone-700 px-1">
                    Page {activePage} / {thumbs.length}
                  </span>
                  <button
                    type="button"
                    disabled={activePage >= thumbs.length}
                    onClick={() => setActivePage((p) => Math.min(thumbs.length, p + 1))}
                    className="p-1 rounded-lg border border-stone-300 hover:bg-stone-50 disabled:opacity-30"
                  >
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              )}
            </div>

            {currentThumb && (
              <div
                ref={pageBoxRef}
                onClick={handlePageClick}
                className="relative w-full overflow-hidden rounded-xl border border-stone-300 bg-stone-50 cursor-crosshair select-none"
              >
                {/* eslint-disable-next-line @next/next/no-img-element */}
                <img src={currentThumb.dataUrl} alt={`Page ${activePage}`} className="w-full h-auto block" />
                {sigDataUrl && (
                  <div
                    style={{
                      left: `${posX * 100}%`,
                      top: `${posY * 100}%`,
                      width: `${sigWidthPct}%`,
                      transform: "translate(-50%, -50%)",
                    }}
                    className="pointer-events-none absolute rounded border border-dashed border-orange-500 bg-orange-50/20 p-1"
                  >
                    {/* eslint-disable-next-line @next/next/no-img-element */}
                    <img src={sigDataUrl} alt="Placed signature" className="w-full h-auto block" />
                    {includeDate && (
                      <p className="text-center text-[9px] text-stone-700 leading-tight mt-0.5">
                        Signed: {new Date().toLocaleDateString("en-GB", { day: "2-digit", month: "short", year: "numeric" })}
                      </p>
                    )}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}

      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3 text-sm">{error}</p>
      )}
    </ToolLayout>
  );
}
