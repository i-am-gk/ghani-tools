"use client";

import { useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob, baseName } from "@/lib/helpers";

type Block = { tag: string; text: string };

export default function WordToPdfPage() {
  const [file, setFile] = useState<File | null>(null);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [error, setError] = useState("");

  async function convert(f: File) {
    setError("");
    setDone(false);
    setBusy(true);
    try {
      const mammoth = await import("mammoth");
      const arrayBuffer = await f.arrayBuffer();
      const { value: html } = await mammoth.convertToHtml({ arrayBuffer });

      // Parse the HTML mammoth produced into simple text blocks.
      const parser = new DOMParser();
      const docEl = parser.parseFromString(html, "text/html");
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

      downloadBlob(pdf.output("blob"), `${baseName(f.name)}.pdf`);
      setDone(true);
    } catch (e) {
      console.error(e);
      setError("Sorry, this Word file could not be converted. Please try a normal .docx file.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="Word to PDF"
      description="Upload a .docx Word document and download it as a PDF. Simple text and headings are kept; very fancy formatting may look simpler in the PDF."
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
        <p className="mt-6 flex items-center gap-2 text-indigo-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Converting your document…
        </p>
      )}
      {done && file && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF ({baseName(file.name)}.pdf) has been downloaded.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
