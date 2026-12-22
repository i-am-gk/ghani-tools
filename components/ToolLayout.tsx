import Link from "next/link";
import { ArrowLeft } from "lucide-react";

type Props = {
  title: string;
  description: string;
  children: React.ReactNode;
};

export default function ToolLayout({ title, description, children }: Props) {
  return (
    <div className="gk-print-shell max-w-4xl mx-auto px-4 py-10">
      <Link
        href="/"
        className="gk-no-print inline-flex items-center gap-1 text-sm font-medium text-orange-700 hover:text-orange-800"
      >
        <ArrowLeft className="w-4 h-4" /> Back to all tools
      </Link>
      <h1 className="gk-no-print mt-4 text-3xl font-bold tracking-tight">{title}</h1>
      <p className="gk-no-print mt-2 text-stone-600">{description}</p>
      <div className="gk-print-body mt-8">{children}</div>
      <p className="gk-no-print mt-8 text-xs text-stone-400 text-center">
        Your file is processed in your browser only. Nothing is uploaded to any server.
      </p>
    </div>
  );
}
