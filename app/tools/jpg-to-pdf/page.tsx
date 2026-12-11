"use client";

import { useState } from "react";
import { jsPDF } from "jspdf";
import { Download, Loader2 } from "lucide-react";
import ToolLayout from "@/components/ToolLayout";
import Dropzone from "@/components/Dropzone";
import { downloadBlob } from "@/lib/helpers";

function readAsDataURL(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as string);
    reader.onerror = () => reject(new Error("Could not read image"));
    reader.readAsDataURL(file);
  });
}

function loadImage(dataUrl: string): Promise<HTMLImageElement> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error("Could not load image"));
    img.src = dataUrl;
  });
}

export default function JpgToPdfPage() {
  const [files, setFiles] = useState<File[]>([]);
  const [busy, setBusy] = useState(false);
  const [done, setDone] = useState(false);
  const [error, setError] = useState("");

  async function convert(list: File[]) {
    setFiles(list);
    setError("");
    setDone(false);
    setBusy(true);
    try {
      const pdf = new jsPDF({ unit: "pt", format: "a4" });
      const pageWidth = pdf.internal.pageSize.getWidth();
      const pageHeight = pdf.internal.pageSize.getHeight();
      const margin = 36;
      const maxW = pageWidth - margin * 2;
      const maxH = pageHeight - margin * 2;

      for (let i = 0; i < list.length; i++) {
        const f = list[i];
        const dataUrl = await readAsDataURL(f);
        const img = await loadImage(dataUrl);
        const format = f.type === "image/png" ? "PNG" : "JPEG";
        const scale = Math.min(maxW / img.width, maxH / img.height, 1);
        const w = img.width * scale;
        const h = img.height * scale;
        const x = (pageWidth - w) / 2;
        const y = (pageHeight - h) / 2;
        if (i > 0) pdf.addPage();
        pdf.addImage(dataUrl, format, x, y, w, h);
      }

      downloadBlob(pdf.output("blob"), "images.pdf");
      setDone(true);
    } catch (e) {
      console.error(e);
      setError("Sorry, these images could not be converted. Please try JPG or PNG images.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <ToolLayout
      title="JPG to PDF"
      description="Upload one or more JPG or PNG images. Each image becomes one page in a single PDF file."
    >
      <Dropzone
        accept="image/*,.jpg,.jpeg,.png"
        multiple
        hint="Accepted: .jpg, .jpeg, .png — you can select several images at once"
        onFiles={(list) => convert(list)}
      />
      {files.length > 0 && !busy && (
        <p className="mt-3 text-sm text-slate-600">{files.length} image{files.length > 1 ? "s" : ""} selected.</p>
      )}
      {busy && (
        <p className="mt-6 flex items-center gap-2 text-indigo-700 font-medium">
          <Loader2 className="w-5 h-5 animate-spin" /> Making your PDF…
        </p>
      )}
      {done && (
        <p className="mt-6 flex items-center gap-2 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-800 px-4 py-3">
          <Download className="w-5 h-5" /> Done! Your PDF (images.pdf) has been downloaded.
        </p>
      )}
      {error && (
        <p className="mt-6 rounded-xl bg-red-50 border border-red-200 text-red-800 px-4 py-3">{error}</p>
      )}
    </ToolLayout>
  );
}
