# GK Tools

All your file tools in one place — a clean, warm website built with Next.js 14, TypeScript and Tailwind CSS.

## Tools (7)

| Tool | Route | What it does |
| --- | --- | --- |
| Word to PDF | `/tools/word-to-pdf` | Upload a `.docx` — it renders with its real colours, fonts, tables and layout (docx-preview), then either download an image PDF (html2canvas + jsPDF) or Print / Save as PDF for a vector, selectable-text PDF |
| PDF to Word | `/tools/pdf-to-word` | Extract text from a PDF, line by line, and download an editable `.docx` (pdfjs-dist + docx) |
| Excel to PDF | `/tools/excel-to-pdf` | Convert `.xlsx` / `.xls` / `.csv` into a PDF table (SheetJS + jspdf-autotable) |
| Image to Text (OCR) | `/tools/image-to-text` | Upload an image, extract English text with Tesseract.js, copy or download `.txt` |
| PDF to Text | `/tools/pdf-to-text` | Extract all text from a PDF, keeping line breaks, copy or download `.txt` |
| JPG to PDF | `/tools/jpg-to-pdf` | Turn one or more JPG/PNG images into a single PDF, one page per image |
| Merge PDF | `/tools/merge-pdf` | Combine 2+ PDFs in your chosen order (pdf-lib) |

## Privacy

All processing happens **in your browser**. Files are never uploaded to any server — there is no backend and no API key.

## Run it

```bash
npm install
npm run dev      # local development at http://localhost:3000
npm run build    # production build
npm start        # run the production build
```

## Deploy to Vercel

Push this folder to GitHub, then import the repository in Vercel. No environment variables are needed.

## Known limitations

- **Word to PDF:** renders the document with its real colours/fonts/layout via docx-preview. “Download PDF” is a picture of the pages (text not selectable); “Print / Save as PDF” uses the browser and gives a vector, selectable-text PDF with the exact colours. Exact Word fonts depend on the fonts installed on the machine, and page-break positions can differ slightly from Word. A guaranteed pixel-perfect, selectable conversion would need a paid API such as CloudConvert or a LibreOffice server.
- **PDF to Word / PDF to Text:** only works on PDFs that contain real text. Scanned-image PDFs have no text to extract — use Image to Text for those.
- **Image to Text (OCR):** English only, works best on clear printed text.
- **Excel to PDF:** only the first sheet is converted.

## Not included

- YouTube video / MP3 downloader (not reliable on Vercel, and against YouTube's rules).
