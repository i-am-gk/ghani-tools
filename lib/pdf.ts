const WORKER_SRC = "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";

type TextItem = { str: string; x: number; y: number };

/**
 * Group pdf.js text items into lines.
 * Items on the same visual line share (almost) the same y coordinate
 * (transform[5] in PDF space, where y grows upwards). Items are sorted
 * left-to-right within a line, and lines top-to-bottom on the page.
 * This keeps the line shape of code, tables and diagrams instead of
 * collapsing a whole page into one run-together paragraph.
 */
function groupIntoLines(items: TextItem[]): string[] {
  const sorted = [...items].sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: { y: number; items: TextItem[] }[] = [];
  for (const item of sorted) {
    const line = lines.find((l) => Math.abs(l.y - item.y) <= 3);
    if (line) {
      line.items.push(item);
    } else {
      lines.push({ y: item.y, items: [item] });
    }
  }
  return lines.map((line) =>
    line.items
      .sort((a, b) => a.x - b.x)
      .map((item) => item.str)
      .join(" ")
      .replace(/\s+/g, " ")
      .trim()
  );
}

/** Extract text as pages of lines: pages[i] is the list of lines on page i. */
export async function extractPdfPages(file: File): Promise<string[][]> {
  const pdfjs = await import("pdfjs-dist");
  pdfjs.GlobalWorkerOptions.workerSrc = WORKER_SRC;
  const data = await file.arrayBuffer();
  const pdf = await pdfjs.getDocument({ data }).promise;
  const pages: string[][] = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    const page = await pdf.getPage(i);
    const content = await page.getTextContent();
    const items: TextItem[] = content.items
      .filter((item) => "str" in item && "transform" in item)
      .map((item) => {
        const textItem = item as { str: string; transform: number[] };
        return {
          str: textItem.str,
          x: textItem.transform[4],
          y: textItem.transform[5],
        };
      })
      .filter((item) => item.str.trim() !== "");
    pages.push(groupIntoLines(items));
  }
  return pages;
}

/** Extract all text from a PDF file, in the browser. Lines kept as lines, pages separated by a blank line. */
export async function extractPdfText(file: File): Promise<string> {
  const pages = await extractPdfPages(file);
  return pages.map((lines) => lines.join("\n")).join("\n\n");
}
