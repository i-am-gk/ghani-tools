import Link from "next/link";
import {
  FileText,
  FilePenLine,
  FileSpreadsheet,
  ScanText,
  FileSearch,
  FileImage,
  Files,
  ShieldCheck,
  Zap,
  FolderDown,
} from "lucide-react";

const tools = [
  {
    slug: "word-to-pdf",
    name: "Word to PDF",
    desc: "Turn a .docx Word document into a clean PDF file.",
    icon: FileText,
    gradient: "from-blue-500 to-indigo-600",
  },
  {
    slug: "pdf-to-word",
    name: "PDF to Word",
    desc: "Extract text from a PDF and get an editable .docx file.",
    icon: FilePenLine,
    gradient: "from-violet-500 to-purple-600",
  },
  {
    slug: "excel-to-pdf",
    name: "Excel to PDF",
    desc: "Convert .xlsx, .xls or .csv spreadsheets into a PDF table.",
    icon: FileSpreadsheet,
    gradient: "from-emerald-500 to-teal-600",
  },
  {
    slug: "image-to-text",
    name: "Image to Text (OCR)",
    desc: "Upload a photo or screenshot and extract the text from it.",
    icon: ScanText,
    gradient: "from-amber-500 to-orange-600",
  },
  {
    slug: "pdf-to-text",
    name: "PDF to Text",
    desc: "Read all the text inside a PDF — copy it or save as .txt.",
    icon: FileSearch,
    gradient: "from-rose-500 to-pink-600",
  },
  {
    slug: "jpg-to-pdf",
    name: "JPG to PDF",
    desc: "Turn one or more JPG or PNG images into a single PDF.",
    icon: FileImage,
    gradient: "from-cyan-500 to-sky-600",
  },
  {
    slug: "merge-pdf",
    name: "Merge PDF",
    desc: "Combine two or more PDFs into one, in the order you choose.",
    icon: Files,
    gradient: "from-fuchsia-500 to-purple-600",
  },
];

export default function Home() {
  return (
    <div>
      <section className="bg-gradient-to-br from-indigo-600 via-violet-600 to-purple-700 text-white">
        <div className="max-w-6xl mx-auto px-4 py-16 sm:py-20 text-center">
          <h1 className="text-4xl sm:text-5xl font-extrabold tracking-tight">
            Ghani Tools
          </h1>
          <p className="mt-3 text-xl sm:text-2xl font-medium text-indigo-100">
            All your file tools in one place
          </p>
          <p className="mt-4 max-w-xl mx-auto text-indigo-100">
            Convert, extract and combine your files for free. No sign-up, no
            uploads — everything happens in your browser.
          </p>
          <div className="mt-8 flex flex-wrap justify-center gap-3 text-sm">
            <span className="inline-flex items-center gap-1.5 bg-white/15 rounded-full px-3 py-1.5">
              <ShieldCheck className="w-4 h-4" /> 100% private
            </span>
            <span className="inline-flex items-center gap-1.5 bg-white/15 rounded-full px-3 py-1.5">
              <Zap className="w-4 h-4" /> Fast &amp; free
            </span>
            <span className="inline-flex items-center gap-1.5 bg-white/15 rounded-full px-3 py-1.5">
              <FolderDown className="w-4 h-4" /> No file uploads
            </span>
          </div>
        </div>
      </section>

      <section className="max-w-6xl mx-auto px-4 py-12">
        <h2 className="text-2xl font-bold tracking-tight">Choose a tool</h2>
        <p className="mt-1 text-slate-600">Pick a tool below to get started.</p>
        <div className="mt-6 grid gap-5 sm:grid-cols-2 lg:grid-cols-3">
          {tools.map((tool) => {
            const Icon = tool.icon;
            return (
              <Link
                key={tool.slug}
                href={`/tools/${tool.slug}`}
                className="group bg-white rounded-2xl border border-slate-200 shadow-sm hover:shadow-lg hover:-translate-y-0.5 transition p-6"
              >
                <span
                  className={`inline-flex w-12 h-12 rounded-xl bg-gradient-to-br ${tool.gradient} text-white items-center justify-center`}
                >
                  <Icon className="w-6 h-6" />
                </span>
                <h3 className="mt-4 text-lg font-semibold group-hover:text-indigo-700">
                  {tool.name}
                </h3>
                <p className="mt-1 text-sm text-slate-600">{tool.desc}</p>
                <span className="mt-4 inline-block text-sm font-medium text-indigo-600">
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
