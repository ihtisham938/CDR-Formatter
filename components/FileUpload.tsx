"use client";

import { useCallback, useState } from "react";

interface Props {
  onFileSelect: (file: File) => void;
  accept?: string;
  disabled?: boolean;
}

export default function FileUpload({
  onFileSelect,
  accept = ".xlsx,.xls",
  disabled = false,
}: Props) {
  const [dragging, setDragging] = useState(false);

  const handleDrop = useCallback(
    (e: React.DragEvent<HTMLDivElement>) => {
      e.preventDefault();
      setDragging(false);
      const file = e.dataTransfer.files[0];
      if (file) onFileSelect(file);
    },
    [onFileSelect]
  );

  const handleChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) onFileSelect(file);
    e.target.value = "";
  };

  return (
    <div
      onDragOver={(e) => { e.preventDefault(); setDragging(true); }}
      onDragLeave={() => setDragging(false)}
      onDrop={handleDrop}
      className={`
        group relative flex flex-col items-center justify-center gap-6
        rounded-2xl border-2 border-dashed p-10 transition-all duration-300
        ${dragging
          ? "border-emerald-400 bg-emerald-50 scale-[1.015] shadow-inner shadow-emerald-100"
          : "border-emerald-200 bg-gradient-to-b from-emerald-50/40 to-slate-50/20 hover:border-emerald-400 hover:bg-emerald-50/60 cursor-pointer"
        }
        ${disabled ? "opacity-50 pointer-events-none" : ""}
      `}
    >
      <input
        type="file"
        accept={accept}
        onChange={handleChange}
        disabled={disabled}
        className="absolute inset-0 opacity-0 cursor-pointer"
      />

      {/* Icon area */}
      <div className="relative flex flex-col items-center gap-3">
        {/* Icon box */}
        <div className={`
          relative flex h-20 w-20 items-center justify-center rounded-2xl transition-all duration-300
          ${dragging
            ? "bg-emerald-100 scale-110 shadow-lg shadow-emerald-200"
            : "bg-white shadow-md border border-slate-100 group-hover:shadow-emerald-100 group-hover:border-emerald-200"}
        `}>
          {/* Excel-style grid lines inside icon */}
          <svg
            className={`h-9 w-9 transition-colors duration-300 ${dragging ? "text-emerald-500" : "text-slate-400 group-hover:text-emerald-500"}`}
            fill="none"
            viewBox="0 0 24 24"
            stroke="currentColor"
            strokeWidth={1.5}
          >
            <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 14.25v-2.625a3.375 3.375 0 00-3.375-3.375h-1.5A1.125 1.125 0 0113.5 7.125v-1.5a3.375 3.375 0 00-3.375-3.375H8.25m6.75 12l-3-3m0 0l-3 3m3-3v6m-1.5-15H5.625c-.621 0-1.125.504-1.125 1.125v17.25c0 .621.504 1.125 1.125 1.125h12.75c.621 0 1.125-.504 1.125-1.125V11.25a9 9 0 00-9-9z" />
          </svg>

          {/* Animated upload arrow badge */}
          <div className={`
            absolute -top-2.5 -right-2.5 flex h-7 w-7 items-center justify-center rounded-full
            bg-emerald-500 shadow-md transition-all duration-300
            ${dragging ? "scale-110" : "animate-upload-bounce"}
          `}>
            <svg className="h-3.5 w-3.5 text-white" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={3}>
              <path strokeLinecap="round" strokeLinejoin="round" d="M4.5 10.5L12 3m0 0l7.5 7.5M12 3v18" />
            </svg>
          </div>
        </div>
      </div>

      {/* Text */}
      <div className="text-center space-y-1.5">
        <p className={`text-base font-bold transition-colors duration-200 ${dragging ? "text-emerald-700" : "text-slate-700"}`}>
          {dragging ? "Release to upload" : "Drop your CDR file here"}
        </p>
        <p className="text-sm text-slate-500">
          or{" "}
          <span className="text-emerald-600 font-semibold underline underline-offset-2 decoration-emerald-300">
            click to browse
          </span>{" "}
          your files
        </p>
      </div>

      {/* Format badges */}
      <div className="flex gap-2.5">
        {[
          { ext: ".xlsx", label: "Excel 2007+" },
          { ext: ".xls",  label: "Excel 97–2003" },
        ].map(({ ext, label }) => (
          <div
            key={ext}
            className="flex items-center gap-2 rounded-lg bg-white border border-slate-200 px-3 py-1.5 shadow-sm"
          >
            <div className="h-2 w-2 rounded-sm bg-emerald-500 shrink-0" />
            <span className="text-xs font-bold text-slate-700">{ext}</span>
            <span className="text-xs text-slate-400">{label}</span>
          </div>
        ))}
      </div>

      {/* Privacy note */}
      <p className="flex items-center gap-1.5 text-xs text-slate-400">
        <svg className="h-3.5 w-3.5 shrink-0 text-emerald-400" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
          <path strokeLinecap="round" strokeLinejoin="round" d="M9 12.75L11.25 15 15 9.75m-3-7.036A11.959 11.959 0 013.598 6 11.99 11.99 0 003 9.749c0 5.592 3.824 10.29 9 11.623 5.176-1.332 9-6.03 9-11.622 0-1.31-.21-2.571-.598-3.751h-.152c-3.196 0-6.1-1.248-8.25-3.285z"/>
        </svg>
        Processed entirely in your browser — nothing is uploaded to any server
      </p>
    </div>
  );
}
