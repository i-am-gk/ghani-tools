"use client";

import { useState } from "react";
import { Copy, Download, Loader2, Check } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadText, baseName } from "@/lib/helpers";

export default function ImageToTextPage() {
  const [file, setFile] = useState<File | null>(null);
  const [progress, setProgress] = useState(0);
  const [status, setStatus] = useState("");
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);

  async function runOcr(f: File) {
    setFile(f);
    setError("");
    setText("");
    setProgress(0);
    setBusy(true);
    try {
      const Tesseract = (await import("tesseract.js")).default;
      const result = await Tesseract.recognize(f, "eng", {
        logger: (m) => {
          if (m.status === "recognizing text") {
            setProgress(Math.round(m.progress * 100));
            setStatus("Reading text from your image…");
          } else {
            setStatus("Getting ready…");
          }
        },
      });
      const extracted = result.data.text.trim();
      if (!extracted) throw new Error("No text was found in this image. Try a clearer image with printed text.");
      setText(extracted);
      setProgress(100);
      setStatus("");
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, the text could not be read from this image. Please try another image."
      );
    } finally {
      setBusy(false);
    }
  }

  async function copyText() {
    await navigator.clipboard.writeText(text);
    setCopied(true);
    setTimeout(() => setCopied(false), 2000);
  }

  return (
    <ToolLayout
      title="Image to Text (OCR)"
      description="Upload a JPG or PNG photo or screenshot and extract the English text from it. Works best on clear, printed text."
    >
      <Dropzone
        accept="image/*,.jpg,.jpeg,.png"
        hint="Accepted: .jpg, .jpeg, .png images"
        onFiles={(files) => runOcr(files[0])}
      />

      {busy && (
        <div className="mt-6">
          <p className="text-indigo-700 font-medium">{status || "Working…"}</p>
          <div className="mt-2 h-3 rounded-full bg-slate-200 overflow-hidden">
            <div className="h-full bg-indigo-600 transition-all" style={{ width: `${progress}%` }} />
          </div>
          <p className="mt-1 text-sm text-slate-500">{progress}% complete</p>
        </div>
      )}

      {text && (
        <div className="mt-6">
          <label className="block text-sm font-semibold text-slate-700 mb-2">Extracted text</label>
          <textarea
            readOnly
            value={text}
            rows={10}
            className="w-full rounded-xl border border-slate-300 bg-white px-4 py-3 text-sm leading-relaxed focus:outline-none focus:ring-2 focus:ring-indigo-500"
          />
          <div className="mt-3 flex flex-wrap gap-3">
            <button
              onClick={copyText}
              className="inline-flex items-center gap-2 rounded-xl bg-indigo-600 text-white font-medium px-4 py-2.5 hover:bg-indigo-700"
            >
              {copied ? <Check className="w-4 h-4" /> : <Copy className="w-4 h-4" />}
              {copied ? "Copied!" : "Copy text"}
            </button>
            <button
              onClick={() => downloadText(text, `${file ? baseName(file.name) : "extracted-text"}.txt`)}
              className="inline-flex items-center gap-2 rounded-xl bg-white border border-slate-300 font-medium px-4 py-2.5 hover:bg-slate-50"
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
