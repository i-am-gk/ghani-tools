"use client";

import { useRef, useState } from "react";
import { UploadCloud } from "lucide-react";
import { formatSize } from "@/lib/helpers";

type Props = {
  accept: string;
  multiple?: boolean;
  hint?: string;
  showFiles?: boolean;
  onFiles: (files: File[]) => void;
};

function matchesAccept(file: File, accept: string): boolean {
  const tokens = accept
    .split(",")
    .map((s) => s.trim().toLowerCase())
    .filter(Boolean);
  if (tokens.length === 0) return true;
  const name = file.name.toLowerCase();
  const type = (file.type || "").toLowerCase();
  return tokens.some((token) => {
    if (token.startsWith(".")) return name.endsWith(token);
    if (token.endsWith("/*")) return type.startsWith(token.slice(0, -1));
    return type === token;
  });
}

export default function Dropzone({ accept, multiple, hint, showFiles = true, onFiles }: Props) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [dragging, setDragging] = useState(false);
  const [picked, setPicked] = useState<File[]>([]);
  const [rejectedNote, setRejectedNote] = useState("");

  function handleFiles(list: FileList | null) {
    if (!list || list.length === 0) return;
    const all = Array.from(list);
    const accepted = all.filter((f) => matchesAccept(f, accept));
    const rejected = all.length - accepted.length;
    if (rejected > 0) {
      setRejectedNote(
        accepted.length === 0
          ? `Unsupported file type. ${hint || `Accepted: ${accept}`}`
          : `Skipped ${rejected} unsupported file${rejected > 1 ? "s" : ""}.`
      );
    } else {
      setRejectedNote("");
    }
    if (accepted.length === 0) return;
    const chosen = multiple ? accepted : [accepted[0]];
    setPicked(chosen);
    onFiles(chosen);
  }

  return (
    <div className="gk-no-print">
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
            ? "border-orange-500 bg-orange-50"
            : "border-stone-300 bg-white hover:border-orange-400 hover:bg-orange-50/50"
        }`}
      >
        <UploadCloud className="w-10 h-10 mx-auto text-orange-700" />
        <p className="mt-3 font-semibold text-stone-800">
          Drag &amp; drop your file{multiple ? "s" : ""} here, or click to browse
        </p>
        <p className="mt-1 text-sm text-stone-500">{hint || `Accepted: ${accept}`}</p>
        <input
          ref={inputRef}
          type="file"
          accept={accept}
          multiple={multiple}
          className="hidden"
          onChange={(e) => {
            handleFiles(e.target.files);
            e.target.value = "";
          }}
        />
      </div>
      {rejectedNote && (
        <p className="mt-3 rounded-lg bg-amber-50 border border-amber-200 px-3 py-2 text-sm text-amber-800">
          {rejectedNote}
        </p>
      )}
      {showFiles && picked.length > 0 && (
        <ul className="mt-3 space-y-1">
          {picked.map((f, i) => (
            <li
              key={`${f.name}-${f.size}-${i}`}
              className="text-sm text-stone-600 bg-white border border-stone-200 rounded-lg px-3 py-2"
            >
              {f.name} <span className="text-stone-400">({formatSize(f.size)})</span>
            </li>
          ))}
        </ul>
      )}
    </div>
  );
}
