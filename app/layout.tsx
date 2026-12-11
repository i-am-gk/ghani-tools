import type { Metadata } from "next";
import Link from "next/link";
import { Wrench } from "lucide-react";
import "./globals.css";

export const metadata: Metadata = {
  title: "Ghani Tools — All your file tools in one place",
  description:
    "Convert Word to PDF, PDF to Word, Excel to PDF, extract text from images and PDFs, JPG to PDF and merge PDFs. All processing happens in your browser — files never leave your device.",
};

export default function RootLayout({ children }: { children: React.ReactNode }) {
  return (
    <html lang="en">
      <body className="min-h-screen flex flex-col">
        <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
          <div className="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between">
            <Link href="/" className="flex items-center gap-2">
              <span className="w-9 h-9 rounded-xl bg-gradient-to-br from-indigo-600 to-violet-600 flex items-center justify-center text-white">
                <Wrench className="w-5 h-5" />
              </span>
              <span className="text-xl font-bold tracking-tight">Ghani Tools</span>
            </Link>
            <span className="hidden sm:inline text-xs font-medium text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-full px-3 py-1">
              100% private — files never leave your browser
            </span>
          </div>
        </header>

        <main className="flex-1">{children}</main>

        <footer className="border-t border-slate-200 bg-white">
          <div className="max-w-6xl mx-auto px-4 py-6 text-center text-sm text-slate-500">
            Made for everyday file work — files never leave your browser.
          </div>
        </footer>
      </body>
    </html>
  );
}
