"use client";

import { useState } from "react";
import { Copy, Download, Loader2, Check } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { copyTextSafely, downloadText, baseName } from "@/lib/helpers";
import { extractPdfPages } from "@/lib/pdf";

export default function PdfToTextPage() {
  const [file, setFile] = useState<File | null>(null);
  const [pageCount, setPageCount] = useState(0);
  const [text, setText] = useState("");
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [copied, setCopied] = useState(false);

  async function convert(f: File) {
    setFile(f);
    setError("");
    setText("");
    setPageCount(0);
    setCopied(false);
    setBusy(true);
    try {
      const pages = await extractPdfPages(f);
      const extracted = pages
        .filter((lines) => lines.length > 0)
        .map((lines) => lines.join("\n"))
        .join("\n\n")
        .trim();
      if (!extracted) {
        throw new Error(
          "No text was found in this PDF. It may be a scanned image — try Image to Text instead.",
        );
      }
      setPageCount(pages.length);
      setText(extracted);
    } catch (e) {
      console.error(e);
      setError(
        e instanceof Error && e.message.startsWith("No text")
          ? e.message
          : "Sorry, this PDF could not be read. Please try another PDF file.",
      );
    } finally {
      setBusy(false);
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
      title="PDF to Text"
      description="Upload a PDF and read all the text inside it while keeping lines, indentation and paragraphs. Copy it or download as a .txt file."
    >
      <Dropzone
        accept=".pdf,application/pdf"
        hint="Accepted: .pdf files"
        onFiles={(files) => convert(files[0])}
      />

      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Reading your PDF…
        </p>
      )}

      {text && (
        <div className="mt-6">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
            <label className="text-sm font-semibold text-stone-700">Extracted text</label>
            <span className="text-xs text-stone-500">
              {pageCount} page{pageCount > 1 ? "s" : ""} · {wordCount} words · {text.length} chars
            </span>
          </div>
          <textarea
            readOnly
            value={text}
            rows={12}
            className="w-full rounded-xl border border-stone-300 bg-white px-4 py-3 font-mono text-xs sm:text-sm leading-relaxed focus:outline-none focus:ring-2 focus:ring-orange-500"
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
