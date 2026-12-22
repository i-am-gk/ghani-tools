"use client";

import { useEffect, useRef, useState } from "react";
import { Copy, Download, Check } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { copyTextSafely, downloadText, baseName } from "@/lib/helpers";

async function normalizeImageForOcr(file: File): Promise<{ blob: Blob; previewUrl: string }> {
  const objectUrl = URL.createObjectURL(file);
  try {
    const img = await new Promise<HTMLImageElement>((resolve, reject) => {
      const el = new Image();
      el.onload = () => resolve(el);
      el.onerror = () => reject(new Error("Could not decode image"));
      el.src = objectUrl;
    });
    const canvas = document.createElement("canvas");
    canvas.width = img.naturalWidth || img.width;
    canvas.height = img.naturalHeight || img.height;
    const ctx = canvas.getContext("2d");
    if (!ctx) return { blob: file, previewUrl: objectUrl };
    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.drawImage(img, 0, 0);
    const pngBlob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob((b) => (b ? resolve(b) : reject(new Error("Canvas export failed"))), "image/png");
    });
    const previewUrl = URL.createObjectURL(pngBlob);
    URL.revokeObjectURL(objectUrl);
    return { blob: pngBlob, previewUrl };
  } catch (e) {
    URL.revokeObjectURL(objectUrl);
    throw e;
  }
}

export default function ImageToTextPage() {
  const [file, setFile] = useState<File | null>(null);
  const [previewUrl, setPreviewUrl] = useState<string>("");
  const [progress, setProgress] = useState(0);
  const [status, setStatus] = useState("");
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);
  const jobRef = useRef(0);

  useEffect(() => {
    return () => {
      if (previewUrl) URL.revokeObjectURL(previewUrl);
    };
  }, [previewUrl]);

  async function runOcr(f: File) {
    const jobId = ++jobRef.current;
    setFile(f);
    setError("");
    setText("");
    setCopied(false);
    setProgress(0);
    setStatus("Preparing image…");
    setBusy(true);
    try {
      const { blob, previewUrl: nextPreview } = await normalizeImageForOcr(f);
      if (jobRef.current !== jobId) {
        URL.revokeObjectURL(nextPreview);
        return;
      }
      setPreviewUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return nextPreview;
      });

      const Tesseract = (await import("tesseract.js")).default;
      const result = await Tesseract.recognize(blob, "eng", {
        logger: (m) => {
          if (jobRef.current !== jobId) return;
          if (m.status === "recognizing text") {
            setProgress(Math.round(m.progress * 100));
            setStatus("Reading text from your image…");
          } else if (m.status === "loading language traineddata") {
            setStatus("Loading English OCR dictionary…");
          } else {
            setStatus("Loading OCR engine…");
          }
        },
      });
      if (jobRef.current !== jobId) return;
      const extracted = result.data.text.trim();
      if (!extracted) {
        throw new Error("No text was found in this image. Try a clearer image with printed text.");
      }
      setText(extracted);
      setProgress(100);
      setStatus("");
    } catch (e) {
      if (jobRef.current !== jobId) return;
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, the text could not be read from this image. Make sure you are online for OCR engine loading and try a clear image.",
      );
    } finally {
      if (jobRef.current === jobId) setBusy(false);
    }
  }

  async function copyText() {
    const ok = await copyTextSafely(text);
    if (ok) {
      setCopied(true);
      setTimeout(() => setCopied(false), 2000);
    } else {
      setError("Could not copy automatically — please select the text box and press Ctrl+C.");
    }
  }

  const wordCount = text ? text.split(/\s+/).filter(Boolean).length : 0;

  return (
    <ToolLayout
      title="Image to Text (OCR)"
      description="Upload a photo or screenshot (JPG, PNG, WebP, BMP) and extract the English text from it. Works best on clear, printed text."
    >
      <Dropzone
        accept="image/*,.jpg,.jpeg,.png,.webp,.bmp"
        hint="Accepted: .jpg, .jpeg, .png, .webp, .bmp images"
        onFiles={(files) => runOcr(files[0])}
      />

      {previewUrl && (
        <div className="mt-6 rounded-2xl border border-stone-200 bg-white p-3">
          <p className="text-xs font-medium text-stone-500 mb-2">Uploaded image preview</p>
          {/* eslint-disable-next-line @next/next/no-img-element */}
          <img
            src={previewUrl}
            alt="Uploaded preview"
            className="max-h-64 mx-auto rounded-lg object-contain"
          />
        </div>
      )}

      {busy && (
        <div className="mt-6">
          <p className="text-orange-700 font-medium">{status || "Working…"}</p>
          <div className="mt-2 h-3 rounded-full bg-stone-200 overflow-hidden">
            <div className="h-full bg-orange-600 transition-all" style={{ width: `${progress}%` }} />
          </div>
          <p className="mt-1 text-sm text-stone-500">{progress}% complete</p>
        </div>
      )}

      {text && (
        <div className="mt-6">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
            <label className="text-sm font-semibold text-stone-700">Extracted text</label>
            <span className="text-xs text-stone-500">
              {wordCount} words · {text.length} chars
            </span>
          </div>
          <textarea
            readOnly
            value={text}
            rows={10}
            className="w-full rounded-xl border border-stone-300 bg-white px-4 py-3 text-sm leading-relaxed focus:outline-none focus:ring-2 focus:ring-orange-500"
          />
          <div className="mt-3 flex flex-wrap gap-3">
            <button
              type="button"
              onClick={copyText}
              className="inline-flex items-center gap-2 rounded-xl bg-orange-600 text-white font-medium px-4 py-2.5 hover:bg-orange-700"
            >
              {copied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
              {copied ? "Copied!" : "Copy text"}
            </button>
            <button
              type="button"
              onClick={() => downloadText(text, `${file ? baseName(file.name) : "extracted-text"}.txt`)}
              className="inline-flex items-center gap-2 rounded-xl bg-white border border-stone-300 font-medium px-4 py-2.5 hover:bg-stone-50"
            >
              <Download className="w-4 h-4" /> Download .txt
            </button>
          </div>
        </div>
      )}

      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
