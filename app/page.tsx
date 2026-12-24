import Link from "next/link";
import {
  FileText,
  FilePenLine,
  FileSpreadsheet,
  ScanText,
  FileSearch,
  FileImage,
  Files,
  Scissors,
  LayoutGrid,
  Images,
  Minimize2,
  Stamp,
  SlidersHorizontal,
  PenTool,
  QrCode,
  ShieldCheck,
  Zap,
  FolderDown,
} from "lucide-react";

const tools = [
  {
    slug: "word-to-pdf",
    name: "Word to PDF",
    desc: "Convert a .docx Word document into a cleanly paginated, searchable PDF keeping colours, tables and code.",
    icon: FileText,
    tile: "bg-orange-100 text-orange-700",
    hover: "group-hover:text-orange-700 hover:border-orange-300",
    link: "text-orange-700",
  },
  {
    slug: "pdf-to-word",
    name: "PDF to Word",
    desc: "Convert a PDF into an editable .docx file preserving colours, fonts, alignment, indentation and tables.",
    icon: FilePenLine,
    tile: "bg-amber-100 text-amber-700",
    hover: "group-hover:text-amber-700 hover:border-amber-300",
    link: "text-amber-700",
  },
  {
    slug: "excel-to-pdf",
    name: "Excel to PDF",
    desc: "Convert .xlsx, .xls or .csv spreadsheets into PDF keeping real colours, merges, borders, charts and Fit-to-Page.",
    icon: FileSpreadsheet,
    tile: "bg-green-100 text-green-700",
    hover: "group-hover:text-green-700 hover:border-green-300",
    link: "text-green-700",
  },
  {
    slug: "image-to-text",
    name: "Image to Text (OCR)",
    desc: "Extract clean English text from documents, screenshots, and colourful posters with automatic noise filtering.",
    icon: ScanText,
    tile: "bg-teal-100 text-teal-700",
    hover: "group-hover:text-teal-700 hover:border-teal-300",
    link: "text-teal-700",
  },
  {
    slug: "pdf-to-text",
    name: "PDF to Text",
    desc: "Extract cleanly ordered text and table rows from a PDF — copy it or save as .txt.",
    icon: FileSearch,
    tile: "bg-rose-100 text-rose-700",
    hover: "group-hover:text-rose-700 hover:border-rose-300",
    link: "text-rose-700",
  },
  {
    slug: "jpg-to-pdf",
    name: "JPG to PDF",
    desc: "Turn JPG, PNG or WebP images into a single PDF — preview thumbnails, reorder pages, and choose size or margins.",
    icon: FileImage,
    tile: "bg-sky-100 text-sky-700",
    hover: "group-hover:text-sky-700 hover:border-sky-300",
    link: "text-sky-700",
  },
  {
    slug: "merge-pdf",
    name: "Merge PDF",
    desc: "Combine two or more PDFs into one, with page counts and custom order.",
    icon: Files,
    tile: "bg-stone-200 text-stone-700",
    hover: "group-hover:text-stone-800 hover:border-stone-400",
    link: "text-stone-700",
  },
  {
    slug: "split-pdf",
    name: "Split PDF",
    desc: "Extract specific pages or ranges (1-3, 5), or split every page into separate PDFs as a ZIP.",
    icon: Scissors,
    tile: "bg-red-100 text-red-700",
    hover: "group-hover:text-red-700 hover:border-red-300",
    link: "text-red-700",
  },
  {
    slug: "organize-pdf",
    name: "Organize PDF",
    desc: "Preview page thumbnails, rotate sideways scans, reorder or remove pages, and save a clean PDF.",
    icon: LayoutGrid,
    tile: "bg-indigo-100 text-indigo-700",
    hover: "group-hover:text-indigo-700 hover:border-indigo-300",
    link: "text-indigo-700",
  },
  {
    slug: "pdf-to-jpg",
    name: "PDF to JPG / PNG",
    desc: "Convert PDF pages into crisp JPG or PNG images — download individually or all together as a ZIP.",
    icon: Images,
    tile: "bg-emerald-100 text-emerald-700",
    hover: "group-hover:text-emerald-700 hover:border-emerald-300",
    link: "text-emerald-700",
  },
  {
    slug: "compress-pdf",
    name: "Compress PDF",
    desc: "Shrink large PDF file sizes with Light, Balanced, or Maximum compression for portals and email.",
    icon: Minimize2,
    tile: "bg-cyan-100 text-cyan-700",
    hover: "group-hover:text-cyan-700 hover:border-cyan-300",
    link: "text-cyan-700",
  },
  {
    slug: "pdf-watermark",
    name: "Page Numbers & Watermark",
    desc: "Stamp Page 1 of N numbering and diagonal or tiled text watermarks onto any PDF with live preview.",
    icon: Stamp,
    tile: "bg-purple-100 text-purple-700",
    hover: "group-hover:text-purple-700 hover:border-purple-300",
    link: "text-purple-700",
  },
  {
    slug: "sign-pdf",
    name: "Sign PDF",
    desc: "Draw, type, or upload your signature, click anywhere on a PDF page to place it, and download.",
    icon: PenTool,
    tile: "bg-pink-100 text-pink-700",
    hover: "group-hover:text-pink-700 hover:border-pink-300",
    link: "text-pink-700",
  },
  {
    slug: "image-compressor",
    name: "Image Compressor & Converter",
    desc: "Shrink photo sizes, resize dimensions, and batch-convert between JPG, PNG, and WebP.",
    icon: SlidersHorizontal,
    tile: "bg-lime-100 text-lime-700",
    hover: "group-hover:text-lime-700 hover:border-lime-300",
    link: "text-lime-700",
  },
  {
    slug: "qr-code",
    name: "QR Code Generator",
    desc: "Create crisp PNG and vector SVG QR codes for links, Wi-Fi networks, email, phone, or text.",
    icon: QrCode,
    tile: "bg-yellow-100 text-yellow-700",
    hover: "group-hover:text-yellow-700 hover:border-yellow-300",
    link: "text-yellow-700",
  },
];

export default function Home() {
  return (
    <div>
      <section className="bg-[#faf7f2]">
        <div className="max-w-6xl mx-auto px-4 py-14 sm:py-20 text-center">
          <span className="inline-block text-xs font-bold tracking-widest uppercase text-orange-700 bg-orange-100 rounded-full px-3 py-1.5">
            GK Tools
          </span>
          <h1 className="mt-5 text-4xl sm:text-5xl font-extrabold tracking-tight text-stone-900">
            Your files, sorted.
          </h1>
          <p className="mt-3 text-xl sm:text-2xl font-medium text-stone-600">
            All your file tools in one place
          </p>
          <p className="mt-4 max-w-xl mx-auto text-stone-600">
            Convert, extract and combine your files for free. No sign-up, no
            uploads — everything happens in your browser.
          </p>
          <div className="mt-8 flex flex-wrap justify-center gap-3 text-sm">
            <span className="inline-flex items-center gap-1.5 bg-white border border-stone-200 rounded-full px-3 py-1.5 text-stone-700 shadow-sm">
              <ShieldCheck className="w-4 h-4 text-green-700" /> 100% private
            </span>
            <span className="inline-flex items-center gap-1.5 bg-white border border-stone-200 rounded-full px-3 py-1.5 text-stone-700 shadow-sm">
              <Zap className="w-4 h-4 text-amber-600" /> Fast &amp; free
            </span>
            <span className="inline-flex items-center gap-1.5 bg-white border border-stone-200 rounded-full px-3 py-1.5 text-stone-700 shadow-sm">
              <FolderDown className="w-4 h-4 text-orange-600" /> No file uploads
            </span>
          </div>
        </div>
      </section>

      <section className="max-w-6xl mx-auto px-4 pb-14">
        <h2 className="text-2xl font-bold tracking-tight text-stone-900">Choose a tool</h2>
        <p className="mt-1 text-stone-600">Pick a tool below to get started.</p>
        <div className="mt-6 grid gap-5 sm:grid-cols-2 lg:grid-cols-3">
          {tools.map((tool) => {
            const Icon = tool.icon;
            return (
              <Link
                key={tool.slug}
                href={`/tools/${tool.slug}`}
                className={`group bg-white rounded-3xl border border-stone-200 shadow-sm hover:shadow-md hover:-translate-y-0.5 transition p-6 ${tool.hover}`}
              >
                <span
                  className={`inline-flex w-12 h-12 rounded-2xl ${tool.tile} items-center justify-center`}
                >
                  <Icon className="w-6 h-6" />
                </span>
                <h3 className="mt-4 text-lg font-semibold text-stone-900">{tool.name}</h3>
                <p className="mt-1 text-sm text-stone-600">{tool.desc}</p>
                <span className={`mt-4 inline-block text-sm font-medium ${tool.link}`}>
                  Open tool →
                </span>
              </Link>
            );
          })}
        </div>
      </section>
    </div>
  );
}
