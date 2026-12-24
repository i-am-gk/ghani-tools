"use client";

import { useEffect, useRef, useState } from "react";
import { jsPDF } from "jspdf";
import { ArrowDown, ArrowUp, Download, Loader2, Trash2, X } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { baseName, downloadBlob, formatSize } from "@/lib/helpers";

type PagePreset = "a4" | "letter" | "fit";
type MarginPreset = "small" | "none";

type ImageEntry = {
  id: string;
  file: File;
  thumbUrl: string;
};

function loadImageElement(file: File): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      URL.revokeObjectURL(url);
      resolve(img);
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error(`Could not load image: ${file.name}`));
    };
    img.src = url;
  });
}

async function normalizeImageToJpeg(file: File): Promise<{ dataUrl: string; width: number; height: number }> {
  const img = await loadImageElement(file);
  const w = img.naturalWidth || img.width;
  const h = img.naturalHeight || img.height;
  if (!w || !h) throw new Error(`Invalid image dimensions: ${file.name}`);
  const canvas = document.createElement("canvas");
  canvas.width = w;
  canvas.height = h;
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error("Canvas context unavailable");
  // Fill white so transparent PNG/WebP backgrounds flatten cleanly onto PDF pages.
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, w, h);
  ctx.drawImage(img, 0, 0, w, h);
  return { dataUrl: canvas.toDataURL("image/jpeg", 0.95), width: w, height: h };
}

export default function JpgToPdfPage() {
  const [entries, setEntries] = useState<ImageEntry[]>([]);
  const [pagePreset, setPagePreset] = useState<PagePreset>("fit");
  const [marginPreset, setMarginPreset] = useState<MarginPreset>("none");
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState<{ name: string; pages: number; blob: Blob } | null>(null);
  const [error, setError] = useState("");
  const entriesRef = useRef<ImageEntry[]>([]);
  entriesRef.current = entries;

  useEffect(() => {
    return () => {
      entriesRef.current.forEach((e) => URL.revokeObjectURL(e.thumbUrl));
    };
  }, []);

  function addFiles(list: File[]) {
    const next: ImageEntry[] = list.map((file, idx) => ({
      id: `${file.name}-${file.size}-${Date.now()}-${idx}`,
      file,
      thumbUrl: URL.createObjectURL(file),
    }));
    setEntries((prev) => [...prev, ...next]);
    setDone(null);
    setError("");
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
    setEntries((prev) => {
      const target = prev[index];
      if (target) URL.revokeObjectURL(target.thumbUrl);
      return prev.filter((_, i) => i !== index);
    });
    setDone(null);
  }

  function clearAll() {
    entries.forEach((e) => URL.revokeObjectURL(e.thumbUrl));
    setEntries([]);
    setDone(null);
    setError("");
  }

  async function convert() {
    if (entries.length === 0) return;
    setError("");
    setDone(null);
    setBusy(true);
    try {
      let pdf: jsPDF | null = null;

      for (let i = 0; i < entries.length; i++) {
        const { dataUrl, width, height } = await normalizeImageToJpeg(entries[i].file);
        const isLandscape = width > height;

        let pageW: number;
        let pageH: number;
        let margin = marginPreset === "none" ? 0 : 24;

        if (pagePreset === "fit") {
          pageW = Math.max(72, width * 0.75);
          pageH = Math.max(72, height * 0.75);
          margin = 0;
        } else {
          const [shortSide, longSide] = pagePreset === "letter" ? [612, 792] : [595.28, 841.89];
          pageW = isLandscape ? longSide : shortSide;
          pageH = isLandscape ? shortSide : longSide;
        }

        const orientation = pageW > pageH ? "l" : "p";
        if (!pdf) {
          pdf = new jsPDF({ orientation, unit: "pt", format: [pageW, pageH], compress: true });
        } else {
          pdf.addPage([pageW, pageH], orientation);
        }

        const maxW = pageW - margin * 2;
        const maxH = pageH - margin * 2;
        const scale = Math.min(maxW / width, maxH / height);
        const drawW = width * scale;
        const drawH = height * scale;
        const x = (pageW - drawW) / 2;
        const y = (pageH - drawH) / 2;
        pdf.addImage(dataUrl, "JPEG", x, y, drawW, drawH);
      }

      if (!pdf) throw new Error("No images to convert.");
      const blob = pdf.output("blob");
      const outName = entries.length === 1 ? `${baseName(entries[0].file.name)}.pdf` : "images.pdf";
      downloadBlob(blob, outName);
      setDone({ name: outName, pages: entries.length, blob });
    } catch (e) {
      console.error(e);
      setError("Sorry, one or more images could not be converted. Please try JPG, PNG, WebP or BMP files.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="JPG to PDF"
      description="Upload one or more images (JPG, PNG, WebP, BMP). Preview thumbnails, reorder pages, choose page size and margins, and combine them into one crisp PDF."
    >
      <Dropzone
        accept="image/*,.jpg,.jpeg,.png,.webp,.bmp"
        multiple
        showFiles={false}
        hint="Accepted: .jpg, .jpeg, .png, .webp, .bmp — select or drop as many as you like"
        onFiles={addFiles}
      />

      {entries.length > 0 && (
        <div className="mt-6 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <span className="text-sm font-medium text-stone-700">
              {entries.length} image{entries.length > 1 ? "s" : ""} ready
            </span>
            <div className="flex flex-wrap items-center gap-3">
              <label className="text-sm text-stone-600 flex items-center gap-2">
                Page size:
                <select
                  value={pagePreset}
                  onChange={(e) => setPagePreset(e.target.value as PagePreset)}
                  className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                >
                  <option value="fit">Fit page to each image (no borders)</option>
                  <option value="a4">A4 (auto orientation)</option>
                  <option value="letter">US Letter (auto orientation)</option>
                </select>
              </label>
              {pagePreset !== "fit" && (
                <label className="text-sm text-stone-600 flex items-center gap-2">
                  Margins:
                  <select
                    value={marginPreset}
                    onChange={(e) => setMarginPreset(e.target.value as MarginPreset)}
                    className="rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-sm text-stone-800"
                  >
                    <option value="small">Small</option>
                    <option value="none">None (full bleed)</option>
                  </select>
                </label>
              )}
              <button
                type="button"
                onClick={clearAll}
                className="inline-flex items-center gap-1 rounded-lg border border-stone-300 bg-white px-2.5 py-1.5 text-xs font-medium text-stone-600 hover:bg-stone-50"
              >
                <Trash2 className="w-3.5 h-3.5" /> Clear
              </button>
            </div>
          </div>

          <ul className="space-y-2">
            {entries.map((entry, i) => (
              <li
                key={entry.id}
                className="flex items-center gap-3 bg-white border border-stone-200 rounded-xl px-3 py-2"
              >
                <span className="w-6 h-6 shrink-0 rounded-full bg-orange-100 text-orange-700 text-xs font-bold flex items-center justify-center">
                  {i + 1}
                </span>
                {/* eslint-disable-next-line @next/next/no-img-element */}
                <img
                  src={entry.thumbUrl}
                  alt={entry.file.name}
                  className="w-10 h-10 shrink-0 rounded-lg object-cover border border-stone-200 bg-stone-50"
                />
                <span className="flex-1 min-w-0">
                  <span className="block truncate text-sm font-medium text-stone-800">{entry.file.name}</span>
                  <span className="block text-xs text-stone-400">{formatSize(entry.file.size)}</span>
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

          <button
            type="button"
            onClick={convert}
            disabled={busy}
            className="inline-flex items-center gap-2 rounded-xl bg-orange-600 text-white font-semibold px-5 py-3 hover:bg-orange-700 disabled:opacity-60"
          >
            {busy ? <Loader2 className="w-5 h-5 animate-spin" /> : <Download className="w-5 h-5" />}
            {busy ? "Making your PDF…" : `Create PDF (${entries.length} page${entries.length > 1 ? "s" : ""})`}
          </button>
        </div>
      )}

      {done && (
        <div className="mt-6 flex flex-wrap items-center justify-between gap-3 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <span className="flex items-center gap-2">
            <Download className="w-5 h-5 shrink-0" />
            Done! Created <strong>{done.name}</strong> ({done.pages} page{done.pages > 1 ? "s" : ""}).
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
