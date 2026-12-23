"use client";

import { useEffect, useRef, useState } from "react";
import { Copy, Download, Check } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { copyTextSafely, downloadText, baseName } from "@/lib/helpers";
import { extractTextFromImage, type OcrMode } from "@/lib/ocr";

const MODES: { id: OcrMode; label: string; hint: string }[] = [
  { id: "auto", label: "Auto (Smart)", hint: "Detects documents vs. posters automatically" },
  { id: "document", label: "Document / Screenshot", hint: "Fast single-pass for clean printed text" },
  { id: "poster", label: "Poster / Graphic", hint: "Multi-pass scan with noise filtering for flyers & banners" },
];

export default function ImageToTextPage() {
  const [file, setFile] = useState<File | null>(null);
  const [mode, setMode] = useState<OcrMode>("auto");
  const [usedMode, setUsedMode] = useState<"document" | "poster" | null>(null);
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

  async function runOcr(f: File, activeMode: OcrMode = mode) {
    const jobId = ++jobRef.current;
    setFile(f);
    setError("");
    setText("");
    setUsedMode(null);
    setCopied(false);
    setProgress(0);
    setStatus("Preparing image…");
    setBusy(true);
    try {
      const result = await extractTextFromImage(f, activeMode, (p) => {
        if (jobRef.current !== jobId) return;
        setProgress(p.progress);
        setStatus(p.status);
      });
      if (jobRef.current !== jobId) {
        URL.revokeObjectURL(result.previewUrl);
        return;
      }
      setPreviewUrl((prev) => {
        if (prev) URL.revokeObjectURL(prev);
        return result.previewUrl;
      });
      setText(result.text);
      setUsedMode(result.usedMode);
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

  function switchMode(nextMode: OcrMode) {
    setMode(nextMode);
    if (file && !busy) {
      runOcr(file, nextMode);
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
      description="Upload a photo, poster, or screenshot (JPG, PNG, WebP, BMP) and extract clean English text. Automatically enhances contrast and filters photo noise."
    >
      <div className="mb-4 flex flex-wrap items-center gap-2">
        <span className="text-xs font-medium text-stone-500 mr-1">Mode:</span>
        {MODES.map((m) => (
          <button
            key={m.id}
            type="button"
            disabled={busy}
            title={m.hint}
            onClick={() => switchMode(m.id)}
            className={`rounded-lg px-3 py-1.5 text-xs font-medium transition-colors ${
              mode === m.id
                ? "bg-orange-600 text-white shadow-sm"
                : "bg-white border border-stone-300 text-stone-700 hover:border-orange-400 hover:text-orange-700"
            } disabled:opacity-60`}
          >
            {m.label}
          </button>
        ))}
      </div>

      <Dropzone
        accept="image/*,.jpg,.jpeg,.png,.webp,.bmp"
        hint="Accepted: .jpg, .jpeg, .png, .webp, .bmp images"
        onFiles={(files) => runOcr(files[0], mode)}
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
              {usedMode === "poster" ? "Multi-pass poster mode · " : usedMode === "document" ? "Document mode · " : ""}
              {wordCount} words · {text.length} chars
            </span>
          </div>
          <textarea
            readOnly
            value={text}
            rows={12}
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
