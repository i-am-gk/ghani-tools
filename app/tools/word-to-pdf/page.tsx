"use client";

import { useEffect, useRef, useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";

/**
 * Word to PDF — faithful version.
 *
 * The old version pulled plain text out of the Word file and re-typed it
 * with jsPDF, which threw away tables, bold, code layout and line breaks
 * (a UML diagram or Java code block collapsed into one long line).
 *
 * This version renders the document as HTML first (mammoth keeps the
 * tables, headings, bold and line breaks), styles that HTML like a real
 * A4 page, then photographs it into a PDF with html2canvas + jsPDF,
 * slicing it into proper A4 pages. The plain-text method is kept only
 * as a last-resort fallback if the render fails.
 */
export default function WordToPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [html, setHtml] = useState("");
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [fallbackUsed, setFallbackUsed] = useState(false);
  const [error, setError] = useState("");
  const previewRef = useRef<HTMLDivElement>(null);
  const pendingRef = useRef<{ buffer: ArrayBuffer; name: string } | null>(null);
  const runRef = useRef(0);

  // When the HTML preview has rendered, photograph it into a PDF.
  useEffect(() => {
    if (!html || !pendingRef.current) return;
    const runId = ++runRef.current;
    const pending = pendingRef.current;
    const timer = setTimeout(async () => {
      try {
        const el = previewRef.current;
        if (!el || runId !== runRef.current) return;

        // Mark code/UML tables: mammoth puts code blocks and ASCII
        // diagrams in a single-cell table with lots of <br> lines.
        // Give those a monospace, whitespace-preserving style so the
        // indentation and line-by-line shape survive.
        el.querySelectorAll("table").forEach((table) => {
          const cells = table.querySelectorAll("td");
          const brs = table.querySelectorAll("br").length;
          if (cells.length === 1 && brs >= 5) table.classList.add("gk-code-table");
        });

        const html2canvas = (await import("html2canvas")).default;
        const canvas = await html2canvas(el, {
          scale: 2,
          useCORS: true,
          backgroundColor: "#ffffff",
          logging: false,
        });

        const pdf = new jsPDF({ unit: "pt", format: "a4" });
        const pageWidth = pdf.internal.pageSize.getWidth(); // 595.28
        const pageHeight = pdf.internal.pageSize.getHeight(); // 841.89
        const pageHeightPx = Math.floor((canvas.width * pageHeight) / pageWidth);
        let rendered = 0;
        let page = 0;
        while (rendered < canvas.height) {
          const sliceHeight = Math.min(pageHeightPx, canvas.height - rendered);
          const slice = document.createElement("canvas");
          slice.width = canvas.width;
          slice.height = sliceHeight;
          const ctx = slice.getContext("2d");
          if (!ctx) throw new Error("Could not draw the page image.");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, slice.width, slice.height);
          ctx.drawImage(canvas, 0, rendered, canvas.width, sliceHeight, 0, 0, canvas.width, sliceHeight);
          const imgHeight = (sliceHeight * pageWidth) / canvas.width;
          if (page > 0) pdf.addPage();
          pdf.addImage(slice.toDataURL("image/jpeg", 0.92), "JPEG", 0, 0, pageWidth, imgHeight);
          rendered += sliceHeight;
          page++;
        }

        downloadBlob(pdf.output("blob"), `${baseName(pending.name)}.pdf`);
        pendingRef.current = null;
        setDone(true);
      } catch (e) {
        console.error(e);
        // Last resort: simple text version, and say so honestly.
        try {
          await convertPlainText(pending.buffer, pending.name);
          pendingRef.current = null;
          setFallbackUsed(true);
          setDone(true);
        } catch (fallbackError) {
          console.error(fallbackError);
          pendingRef.current = null;
          setError("Sorry, this Word file could not be converted. Please try a normal .docx file.");
        }
      } finally {
        setBusy(false);
      }
    }, 60);
    return () => clearTimeout(timer);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [html]);

  async function convertPlainText(arrayBuffer: ArrayBuffer, name: string) {
    const mammoth = await import("mammoth");
    const { value: htmlText } = await mammoth.convertToHtml({ arrayBuffer });
    const parser = new DOMParser();
    const docEl = parser.parseFromString(htmlText, "text/html");
    type Block = { tag: string; text: string };
    const blocks: Block[] = [];
    docEl.body.querySelectorAll("h1, h2, h3, h4, p, li").forEach((el) => {
      const text = (el.textContent || "").trim();
      if (text) blocks.push({ tag: el.tagName.toLowerCase(), text });
    });
    if (blocks.length === 0) {
      const raw = (await mammoth.extractRawText({ arrayBuffer })).value;
      raw.split(/\n+/).forEach((t) => {
        const text = t.trim();
        if (text) blocks.push({ tag: "p", text });
      });
    }
    if (blocks.length === 0) throw new Error("No readable text found in this Word file.");
    const pdf = new jsPDF({ unit: "pt", format: "a4" });
    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const margin = 56;
    const maxWidth = pageWidth - margin * 2;
    let y = margin;
    for (const block of blocks) {
      const isHeading = block.tag.startsWith("h");
      const size = block.tag === "h1" ? 20 : block.tag === "h2" ? 16 : block.tag === "h3" ? 13 : 11;
      pdf.setFont("helvetica", isHeading ? "bold" : "normal");
      pdf.setFontSize(size);
      const lines = pdf.splitTextToSize(block.text, maxWidth);
      const lineHeight = size * 1.5;
      for (const line of lines) {
        if (y + lineHeight > pageHeight - margin) {
          pdf.addPage();
          y = margin;
        }
        pdf.text(line, margin, y);
        y += lineHeight;
      }
      y += isHeading ? 8 : 4;
    }
    downloadBlob(pdf.output("blob"), `${baseName(name)}.pdf`);
  }

  async function convert(f: File) {
    setError("");
    setDone(false);
    setFallbackUsed(false);
    setBusy(true);
    try {
      const mammoth = await import("mammoth");
      const arrayBuffer = await f.arrayBuffer();
      const { value: htmlText } = await mammoth.convertToHtml({ arrayBuffer });
      if (!htmlText.trim()) throw new Error("No readable content found in this Word file.");
      pendingRef.current = { buffer: arrayBuffer, name: f.name };
      setHtml(htmlText);
    } catch (e) {
      console.error(e);
      setBusy(false);
      setError("Sorry, this Word file could not be converted. Please try a normal .docx file.");
    }
  }

  return (
    <ToolLayout
      title="Word to PDF"
      description="Upload a .docx Word document and download it as a PDF that looks like your document — headings, tables, bold text, code blocks and diagrams keep their shape as much as possible."
    >
      <Dropzone
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        hint="Accepted: .docx Word documents"
        onFiles={(files) => {
          setFile(files[0]);
          convert(files[0]);
        }}
      />
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-orange-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Converting your document…
        </p>
      )}
      {done && file && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-green-50 border border-green-200 text-green-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF ({baseName(file.name)}.pdf) has been downloaded.
        </p>
      )}
      {fallbackUsed && (
        <p className="mt-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-800 px-4 py-3 text-sm">
          Note: the full layout could not be rendered for this file, so a simple text version was used instead — the words are all there, but tables and code layout may look simpler.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
      {html && (
        <div className="mt-8">
          <p className="text-sm font-semibold text-stone-700 mb-2">Preview — this is how your PDF will look:</p>
          <div className="rounded-2xl border border-stone-200 bg-stone-100 p-3 sm:p-4 overflow-x-auto">
            <div ref={previewRef} className="gk-doc" dangerouslySetInnerHTML={{ __html: html }} />
          </div>
        </div>
      )}
    </ToolLayout>
  );
}
