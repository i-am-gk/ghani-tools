"use client";

import { useState } from "react";
import { Copy, Download, Loader2, Check } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadText, baseName } from "@/lib/helpers";
import { extractPdfText } from "@/lib/pdf";

export default function PdfToTextPage() {
  const [file, setFile] = useState<File | null>(null);
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);

  async function convert(f: File) {
    setFile(f);
    setError("");
    setText("");
    setBusy(true);
    try {
      const extracted = await extractPdfText(f);
      if (!extracted.trim()) throw new Error("No text was found in this PDF. It may be a scanned image — try Image to Text instead.");
      setText(extracted.trim());
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, this PDF could not be read. Please try another PDF file."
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
      title="PDF to Text"
      description="Upload a PDF and read all the text inside it. Copy it or download it as a .txt file."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        hint="Accepted: .pdf files"
        onFiles={(files) => convert(files[0])}
      />

      {busy && (
        <p className="mt-6 flex items-center gap-2 text-indigo-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading your PDF…
        </p>
      )}

      {text && (
        <div className="mt-6">
          <label className="block text-sm font-semibold text-slate-700 mb-2">Extracted text</label>
          <textarea
            readOnly
            value={text}
            rows={12}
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
