import Link from "next/link";
import { ArrowLeft } from "lucide-react";

type Props = {
  title: string;
  description: string;
  children: React.ReactNode;
};

export default function ToolLayout({ title, description, children }: Props) {
  return (
    <div className="max-w-3xl mx-auto px-4 py-10">
      <Link href="/" className="inline-flex items-center gap-1 text-sm font-medium text-indigo-600 hover:text-indigo-800">
        <ArrowLeft className="w-4 h-4" /> Back to all tools
      </Link>
      <h1 className="mt-4 text-3xl font-bold tracking-tight">{title}</h1>
      <p className="mt-2 text-slate-600">{description}</p>
      <div className="mt-8">{children}</div>
      <p className="mt-8 text-xs text-slate-400 text-center">
        Your file is processed in your browser only. Nothing is uploaded to any server.
      </p>
    </div>
  );
}
