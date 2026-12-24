# GK Tools

All your file tools in one place — a clean, warm website built with Next.js 14, TypeScript and Tailwind CSS.

## Tools (15)

| Tool | Route | What it does |
| --- | --- | --- |
| Word to PDF | `/tools/word-to-pdf` | Upload a `.docx` — renders with its real colours, fonts, tables, headers and DOM pagination, then downloads a crisp searchable PDF (or Print / Save as PDF for pure browser vector output) |
| PDF to Word | `/tools/pdf-to-word` | Convert a PDF into an editable `.docx` preserving colours, fonts, alignment, indentation, tables and page breaks |
| Excel to PDF | `/tools/excel-to-pdf` | Convert `.xlsx` / `.xls` / `.csv` sheets into formatted PDFs keeping real cell colours, merges, borders, charts and Fit-to-Page |
| Image to Text (OCR) | `/tools/image-to-text` | Extract English text from documents, screenshots and posters with contrast enhancement and multi-pass noise filtering |
| PDF to Text | `/tools/pdf-to-text` | Extract cleanly ordered text and grouped table rows from a PDF, copy or download `.txt` |
| JPG to PDF | `/tools/jpg-to-pdf` | Turn JPG, PNG, WebP or BMP images into a single PDF with thumbnail previews, page order, borderless fit-to-image, or A4/Letter |
| Merge PDF | `/tools/merge-pdf` | Combine 2+ PDFs in your chosen order with page counts (pdf-lib) |
| Split PDF | `/tools/split-pdf` | Extract specific pages or ranges (`1-3, 5`), or split every page into separate PDFs in a ZIP |
| Organize PDF | `/tools/organize-pdf` | Preview page thumbnails, rotate, reorder, or delete pages, and save a clean lossless PDF |
| PDF to JPG / PNG | `/tools/pdf-to-jpg` | Convert PDF pages into high-resolution JPG or PNG images individually or as a ZIP, with optional white-border trimming |
| Compress PDF | `/tools/compress-pdf` | Shrink large PDFs with Light, Balanced, or Maximum compression (or lossless structure optimization) |
| Page Numbers & Watermark | `/tools/pdf-watermark` | Stamp `Page 1 of N` numbering and diagonal or tiled watermarks onto any PDF with live preview |
| Sign PDF | `/tools/sign-pdf` | Draw, type, or upload a signature, place it visually on any PDF page, optionally add date, and download |
| Image Compressor & Converter | `/tools/image-compressor` | Batch-compress, resize, and convert images between JPG, PNG, and WebP |
| QR Code Generator | `/tools/qr-code` | Generate custom PNG & vector SVG QR codes for links, Wi-Fi, email, phone, or text |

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

- **Word to PDF:** renders the document client-side via `docx-preview` with smart DOM pagination and an invisible selectable-text layer on downloaded PDFs. Exact Word fonts depend on fonts installed on the viewer's device (standard fallback stacks are applied automatically). A guaranteed 100% Word-engine-identical server conversion would require LibreOffice or a cloud conversion API.
- **PDF to Word / PDF to Text:** only works on PDFs that contain real text. Scanned-image PDFs have no text to extract — use Image to Text for those.
- **Image to Text (OCR):** English only, works best on clear printed text (requires network access the first time to fetch Tesseract's language data).

## Not included

- YouTube video / MP3 downloader (not reliable on Vercel, and against YouTube's rules).
