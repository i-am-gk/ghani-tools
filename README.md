# GK Tools

All your file tools in one place — a clean, warm website built with Next.js 14, TypeScript and Tailwind CSS.

## Tools (7)

| Tool | Route | What it does |
| --- | --- | --- |
| Word to PDF | `/tools/word-to-pdf` | Upload a `.docx` — renders with its real colours, fonts, tables, headers and DOM pagination, then downloads a crisp searchable PDF (or Print / Save as PDF for pure browser vector output) |
| PDF to Word | `/tools/pdf-to-word` | Extract text from a PDF preserving lines, indentation, bold/italic/monospace styles and page breaks into an editable `.docx` (pdfjs-dist + docx) |
| Excel to PDF | `/tools/excel-to-pdf` | Convert all non-empty sheets of `.xlsx` / `.xls` / `.csv` into formatted PDF tables (SheetJS + jspdf-autotable) |
| Image to Text (OCR) | `/tools/image-to-text` | Upload an image, extract English text with Tesseract.js, copy or download `.txt` |
| PDF to Text | `/tools/pdf-to-text` | Extract all text from a PDF, keeping lines and paragraph spacing, copy or download `.txt` |
| JPG to PDF | `/tools/jpg-to-pdf` | Turn JPG, PNG, WebP or BMP images into a single PDF with custom page order and page size |
| Merge PDF | `/tools/merge-pdf` | Combine 2+ PDFs in your chosen order with page counts (pdf-lib) |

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
