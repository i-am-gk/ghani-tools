const WORKER_SRC = "/pdf.worker.min.js";

export type PdfPageThumb = {
  pageNumber: number; // 1-based
  width: number;
  height: number;
  dataUrl: string;
};

export type RenderedPdfImage = {
  pageNumber: number; // 1-based
  width: number;
  height: number;
  blob: Blob;
  url: string;
};

export type ParsedRangeResult = {
  groups: number[][]; // Each range group as 1-based page numbers
  uniquePages: number[]; // Deduplicated sorted/ordered 1-based pages
  error?: string;
};

/**
 * Parse a human-friendly page range string such as "1-3, 5, 8-10" against `maxPage`.
 * Preserves group boundaries (useful for splitting into separate PDFs) and validates bounds.
 */
export function parsePageRanges(raw: string, maxPage: number): ParsedRangeResult {
  const trimmed = raw.trim();
  if (!trimmed) {
    return { groups: [], uniquePages: [], error: "Enter at least one page number or range (e.g. 1-3, 5)." };
  }

  const tokens = trimmed.split(",").map((t) => t.trim()).filter(Boolean);
  const groups: number[][] = [];
  const seen = new Set<number>();
  const uniquePages: number[] = [];

  for (const tok of tokens) {
    const single = tok.match(/^(\d+)$/);
    if (single) {
      const p = parseInt(single[1], 10);
      if (p < 1 || p > maxPage) {
        return {
          groups: [],
          uniquePages: [],
          error: `Page ${p} is out of range (this PDF has ${maxPage} page${maxPage !== 1 ? "s" : ""}).`,
        };
      }
      groups.push([p]);
      if (!seen.has(p)) {
        seen.add(p);
        uniquePages.push(p);
      }
      continue;
    }

    const range = tok.match(/^(\d+)\s*-\s*(\d+)$/);
    if (range) {
      const a = parseInt(range[1], 10);
      const b = parseInt(range[2], 10);
      if (a < 1 || b < 1 || a > maxPage || b > maxPage) {
        return {
          groups: [],
          uniquePages: [],
          error: `Range "${tok}" is out of range (1–${maxPage}).`,
        };
      }
      if (a > b) {
        return {
          groups: [],
          uniquePages: [],
          error: `Invalid range "${tok}" — start page must be ≤ end page.`,
        };
      }
      const grp: number[] = [];
      for (let p = a; p <= b; p++) {
        grp.push(p);
        if (!seen.has(p)) {
          seen.add(p);
          uniquePages.push(p);
        }
      }
      groups.push(grp);
      continue;
    }

    return {
      groups: [],
      uniquePages: [],
      error: `Could not understand "${tok}". Use numbers and ranges like 1-3, 5.`,
    };
  }

  return { groups, uniquePages };
}

/** Format a sorted array of 1-based page numbers cleanly into compact ranges like "1-3, 5". */
export function formatPagesToRanges(pages: number[]): string {
  const sorted = [...new Set(pages)].sort((a, b) => a - b);
  if (sorted.length === 0) return "";
  const parts: string[] = [];
  let start = sorted[0];
  let end = sorted[0];
  for (let i = 1; i < sorted.length; i++) {
    if (sorted[i] === end + 1) {
      end = sorted[i];
    } else {
      parts.push(start === end ? `${start}` : `${start}-${end}`);
      start = sorted[i];
      end = sorted[i];
    }
  }
  parts.push(start === end ? `${start}` : `${start}-${end}`);
  return parts.join(", ");
}

/** Render lightweight JPEG thumbnails for every page in a PDF via pdfjs-dist. */
export async function renderPdfThumbnails(
  arrayBuffer: ArrayBuffer,
  options?: { maxWidth?: number; onProgress?: (done: number, total: number) => void },
): Promise<PdfPageThumb[]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;

  // Copy buffer because pdfjs transfers/detaches the underlying ArrayBuffer to the worker.
  const copy = new Uint8Array(arrayBuffer).slice();
  const pdf = await pdfjs.getDocument({ data: copy }).promise;
  const maxWidth = options?.maxWidth ?? 260;
  const thumbs: PdfPageThumb[] = [];

  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const baseVp = page.getViewport({ scale: 1 });
    const scale = Math.min(1.5, maxWidth / Math.max(1, baseVp.width));
    const vp = page.getViewport({ scale });

    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(vp.width));
    canvas.height = Math.max(1, Math.round(vp.height));
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("Canvas context unavailable");

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    thumbs.push({
      pageNumber: i,
      width: canvas.width,
      height: canvas.height,
      dataUrl: canvas.toDataURL("image/jpeg", 0.82),
    });
    options?.onProgress?.(i, pdf.numPages);
  }

  return thumbs;
}

/** Render selected 1-based pages of a PDF into high-resolution JPG or PNG image blobs. */
export async function renderPdfPagesToImages(
  arrayBuffer: ArrayBuffer,
  options: {
    pageNumbers: number[];
    scale: number;
    format: "jpeg" | "png";
    jpegQuality?: number;
    onProgress?: (done: number, total: number) => void;
  },
): Promise<RenderedPdfImage[]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;

  const copy = new Uint8Array(arrayBuffer).slice();
  const pdf = await pdfjs.getDocument({ data: copy }).promise;
  const mime = options.format === "png" ? "image/png" : "image/jpeg";
  const quality = options.jpegQuality ?? 0.92;
  const results: RenderedPdfImage[] = [];

  const validPages = options.pageNumbers.filter((p) => p >= 1 && p <= pdf.numPages);
  for (let idx = 0; idx < validPages.length; idx++) {
    const pageNum = validPages[idx];
    const page = await pdf.getPage(pageNum);
    const vp = page.getViewport({ scale: options.scale });

    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(vp.width));
    canvas.height = Math.max(1, Math.round(vp.height));
    const ctx = canvas.getContext("2d");
    if (!ctx) throw new Error("Canvas context unavailable");

    ctx.fillStyle = "#ffffff";
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;

    const blob = await new Promise<Blob>((resolve, reject) => {
      canvas.toBlob(
        (b) => (b ? resolve(b) : reject(new Error(`Failed to export page ${pageNum}`))),
        mime,
        options.format === "jpeg" ? quality : undefined,
      );
    });

    results.push({
      pageNumber: pageNum,
      width: canvas.width,
      height: canvas.height,
      blob,
      url: URL.createObjectURL(blob),
    });
    options.onProgress?.(idx + 1, validPages.length);
  }

  return results;
}
