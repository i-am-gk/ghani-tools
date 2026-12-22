import type { Metadata } from "next";
import Link from "next/link";
import "./globals.css";

export const metadata: Metadata = {
  title: "GK — File tools, made simple",
  description:
    "Convert Word to PDF, PDF to Word, Excel to PDF, extract text from images and PDFs, JPG to PDF and merge PDFs. All processing happens in your browser — files never leave your device.",
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body className="min-h-screen flex flex-col">
        <header className="gk-no-print bg-[#fffdf8] border-b border-stone-200 sticky top-0 z-10">
          <div className="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between">
            <Link href="/" className="flex items-center gap-2.5">
              <span className="w-10 h-10 rounded-2xl bg-[#ea580c] flex items-center justify-center text-white text-lg font-extrabold tracking-tight shadow-sm">
                GK
              </span>
              <span className="leading-tight">
                <span className="block text-xl font-extrabold tracking-tight text-stone-900">GK Tools</span>
                <span className="block text-xs text-stone-500">File tools, made simple</span>
              </span>
            </Link>
            <span className="hidden sm:inline text-xs font-medium text-green-800 bg-green-50 border border-green-200 rounded-full px-3 py-1">
              100% private — files never leave your browser
            </span>
          </div>
        </header>

        <main className="flex-1">{children}</main>

        <footer className="gk-no-print border-t border-stone-200 bg-[#fffdf8]">
          <div className="max-w-6xl mx-auto px-4 py-6 text-center text-sm text-stone-500">
            GK — made for everyday file work. Your files never leave your browser.
          </div>
        </footer>
      </body>
    </html>
  );
}
