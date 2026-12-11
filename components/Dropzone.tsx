"use client";

import { useRef, useState } from "react";
import { UploadCloud } from "lucide-react";
import { formatSize } from "@/lib/helpers";

type Props = {
  accept: string;
  multiple?: boolean;
  hint?: string;
  onFiles: (files: File[]) => void;
};

export default function Dropzone({ accept, multiple, hint, onFiles }: Props) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [picked, setPicked] = useState<File[]>([]);

  function handleFiles(list: FileList | null) {
    if (!list || list.length === 0) return;
    const files = Array.from(list);
    setPicked(files);
    onFiles(files);
  }

  return (
    <div>
      <div
        onClick={() => inputRef.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={(e) => {
          e.preventDefault();
          setDragging(false);
          handleFiles(e.dataTransfer.files);
        }}
        className={`cursor-pointer rounded-2xl border-2 border-dashed px-6 py-10 text-center transition ${
          dragging
            ? "border-indigo-500 bg-indigo-50"
            : "border-slate-300 bg-white hover:border-indigo-400 hover:bg-indigo-50/50"
        }`}
      >
        <UploadCloud className="w-10 h-10 mx-auto text-indigo-600" />
        <p className="mt-3 font-semibold text-slate-800">
          Drag &amp; drop your file{multiple ? "s" : ""} here, or click to browse
        </p>
        <p className="mt-1 text-sm text-slate-500">{hint || `Accepted: ${accept}`}</p>
        <input
          ref={inputRef}
          type="file"
          accept={accept}
          multiple={multiple}
          className="hidden"
          onChange={(e) => handleFiles(e.target.files)}
        />
      </div>
      {picked.length > 0 && (
        <ul className="mt-3 space-y-1">
          {picked.map((f) => (
            <li key={f.name} className="text-sm text-slate-600 bg-white border border-slate-200 rounded-lg px-3 py-2">
              {f.name} <span className="text-slate-400">({formatSize(f.size)})</span>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
