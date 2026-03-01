"use client";

import { useEffect, useState } from "react";
import FileUpload from "@/components/FileUpload";
import OperatorSelector from "@/components/OperatorSelector";
import { readExcelFile, type SheetData } from "@/lib/excel";
import { writeStyledExcelFile } from "@/lib/excel-style";
import { detectOperator, parseCDR } from "@/lib/cdr/parsers";
import { buildOutputSheets } from "@/lib/cdr/output";
import type { OperatorId } from "@/lib/cdr/types";

type Status = "idle" | "reading" | "processing" | "done" | "error";

const OUTPUT_SHEETS = ["CDR Data", "Summary", "IMEI Summary", "Location Summary", "Addresses"];

function formatSize(bytes: number) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

// ── Animated background ────────────────────────────────────────────────────────

function AnimatedBackground() {
  return (
    <div className="fixed inset-0 -z-10 overflow-hidden bg-gradient-to-br from-slate-900 via-slate-800 to-emerald-950">
      {/* Orb A — top-left */}
      <div
        className="absolute -top-40 -left-40 h-[520px] w-[520px] rounded-full bg-emerald-500/20 blur-[90px]"
        style={{ animation: "floatA 13s ease-in-out infinite" }}
      />
      {/* Orb B — bottom-right */}
      <div
        className="absolute -bottom-32 -right-32 h-[420px] w-[420px] rounded-full bg-emerald-400/15 blur-[80px]"
        style={{ animation: "floatB 17s ease-in-out infinite" }}
      />
      {/* Orb C — center */}
      <div
        className="absolute top-1/2 left-1/2 -translate-x-1/2 -translate-y-1/2 h-[280px] w-[280px] rounded-full bg-teal-400/10 blur-[70px]"
        style={{ animation: "floatC 21s ease-in-out infinite" }}
      />
      {/* Dot grid */}
      <div
        className="absolute inset-0"
        style={{
          backgroundImage: "radial-gradient(circle, rgba(255,255,255,0.07) 1px, transparent 1px)",
          backgroundSize: "32px 32px",
          animation: "gridFade 6s ease-in-out infinite",
        }}
      />
    </div>
  );
}

// ── Step pill ──────────────────────────────────────────────────────────────────

function StepPill({ n, label, state }: { n: number; label: string; state: "done" | "active" | "idle" }) {
  return (
    <div className="flex items-center gap-2">
      <div className={`
        flex h-7 w-7 shrink-0 items-center justify-center rounded-full text-xs font-bold transition-all duration-300
        ${state === "done"   ? "bg-emerald-500 text-white shadow-[0_0_14px_rgba(52,211,153,0.6)]" :
          state === "active" ? "border-2 border-emerald-400 text-emerald-300 bg-white/10 animate-ring-pulse" :
                               "border-2 border-white/20 text-white/30 bg-transparent"}
      `}>
        {state === "done"
          ? <svg className="h-3.5 w-3.5 animate-pop-in" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={3}><path strokeLinecap="round" strokeLinejoin="round" d="M5 13l4 4L19 7"/></svg>
          : n}
      </div>
      <span className={`text-xs font-semibold transition-colors duration-300
        ${state === "done" ? "text-emerald-300" : state === "active" ? "text-white" : "text-white/30"}`}>
        {label}
      </span>
    </div>
  );
}

// ── Loading overlay ────────────────────────────────────────────────────────────

function LoadingOverlay({ message, sub }: { message: string; sub: string }) {
  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/85 backdrop-blur-md">
      <div className="flex flex-col items-center gap-6 rounded-2xl bg-white px-12 py-10 shadow-2xl shadow-black/40 mx-4 border border-slate-100 animate-panel-in">
        <div className="flex items-end gap-1.5" style={{ height: 44 }}>
          {[0, 1, 2, 3, 4, 5].map((i) => (
            <div
              key={i}
              className="w-2.5 rounded-full bg-emerald-500 origin-bottom"
              style={{ height: "100%", animation: `barPulse 1s ease-in-out ${i * 0.12}s infinite` }}
            />
          ))}
        </div>
        <div className="text-center">
          <p className="text-lg font-bold text-slate-800">{message}</p>
          <p className="mt-1 text-sm text-slate-500">{sub}</p>
        </div>
      </div>
    </div>
  );
}

// ── Main ───────────────────────────────────────────────────────────────────────

export default function Home() {
  const [status, setStatus]                   = useState<Status>("idle");
  const [error, setError]                     = useState<string | null>(null);
  const [fileName, setFileName]               = useState<string>("");
  const [fileSize, setFileSize]               = useState<number>(0);
  const [sheets, setSheets]                   = useState<Record<string, SheetData>>({});
  const [resultSheets, setResultSheets]       = useState<Record<string, SheetData> | null>(null);
  const [detectedOperator, setDetectedOperator] = useState<OperatorId | null>(null);
  const [selectedOperator, setSelectedOperator] = useState<OperatorId | null>(null);
  const [recordCount, setRecordCount]         = useState<number>(0);

  useEffect(() => {
    const first = Object.values(sheets)[0] ?? null;
    if (!first) { setDetectedOperator(null); return; }
    setDetectedOperator(detectOperator(first));
    setSelectedOperator(null);
  }, [sheets]);

  const handleFileSelect = async (file: File) => {
    setError(null);
    setResultSheets(null);
    setRecordCount(0);
    setFileName(file.name);
    setFileSize(file.size);
    setStatus("reading");
    try {
      const { sheets: parsed } = readExcelFile(await file.arrayBuffer());
      setSheets(parsed);
      setStatus("idle");
    } catch {
      setError("Failed to read the Excel file. Make sure it is a valid .xlsx or .xls file.");
      setStatus("error");
    }
  };

  const handleProcess = async () => {
    setStatus("processing");
    setError(null);
    try {
      const operatorId = selectedOperator ?? detectedOperator;
      if (!operatorId) {
        setError("Could not detect the operator. Please select one manually.");
        setStatus("error");
        return;
      }
      const records = parseCDR(Object.values(sheets)[0], operatorId);
      setRecordCount(records.length);
      setResultSheets(buildOutputSheets(records));
      setStatus("done");
    } catch (e) {
      setError("Processing failed. Check the console for details.");
      console.error(e);
      setStatus("error");
    }
  };

  const handleDownload = () => {
    if (!resultSheets) return;
    const blob = writeStyledExcelFile(resultSheets);
    const url  = URL.createObjectURL(blob);
    const a    = document.createElement("a");
    a.href     = url;
    a.download = `processed_${fileName || "output.xlsx"}`;
    a.click();
    URL.revokeObjectURL(url);
  };

  const handleReset = () => {
    setStatus("idle");
    setError(null);
    setFileName("");
    setFileSize(0);
    setSheets({});
    setResultSheets(null);
    setDetectedOperator(null);
    setSelectedOperator(null);
    setRecordCount(0);
  };

  const hasFile   = Object.keys(sheets).length > 0;
  const isLoading = status === "reading" || status === "processing";

  // Derive which step panel to show
  const panel: "upload" | "process" | "done" =
    status === "done" ? "done" :
    hasFile           ? "process" :
                        "upload";

  return (
    <main className="min-h-screen flex flex-col">
      <AnimatedBackground />

      {isLoading && (
        <LoadingOverlay
          message={status === "reading" ? "Reading File" : "Processing Records"}
          sub={status === "reading" ? "Parsing your Excel file…" : "Building 5 output sheets…"}
        />
      )}

      {/* Navbar */}
      <header className="sticky top-0 z-10 border-b border-white/10 bg-slate-900/75 backdrop-blur-xl">
        <div className="mx-auto flex h-14 max-w-lg items-center gap-3 px-4">
          <div className="flex h-8 w-8 items-center justify-center rounded-lg bg-emerald-500 animate-icon-glow">
            <svg className="h-4 w-4 text-white" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
              <path strokeLinecap="round" strokeLinejoin="round" d="M3 10h18M3 6h18M3 14h10"/>
            </svg>
          </div>
          <span className="font-bold text-white text-sm tracking-tight">CDR Excel Formatter</span>
          <div className="ml-auto flex items-center gap-1.5 rounded-full bg-emerald-500/15 border border-emerald-500/30 px-3 py-1 text-xs font-medium text-emerald-400">
            <span className="h-1.5 w-1.5 rounded-full bg-emerald-400 animate-pulse" />
            4 operators ready
          </div>
        </div>
      </header>

      {/* Main card */}
      <div className="flex flex-1 items-start justify-center px-4 py-8">
        <div className="w-full max-w-lg">

          {/* Step tracker */}
          <div className="mb-4 flex items-center gap-2 rounded-2xl border border-white/10 bg-white/5 backdrop-blur-sm px-5 py-3.5 shadow-sm animate-fade-up">
            <StepPill n={1} label="Upload"   state={hasFile ? "done" : "active"} />
            <div className={`flex-1 h-px transition-colors duration-700 ${hasFile ? "bg-emerald-400" : "bg-white/15"}`} />
            <StepPill n={2} label="Process"  state={status === "done" ? "done" : hasFile ? "active" : "idle"} />
            <div className={`flex-1 h-px transition-colors duration-700 ${status === "done" ? "bg-emerald-400" : "bg-white/15"}`} />
            <StepPill n={3} label="Download" state={status === "done" ? "active" : "idle"} />
          </div>

          {/* Content card — keyed so it re-animates on panel change */}
          <div key={panel} className="rounded-2xl border border-slate-200/80 bg-white shadow-2xl shadow-black/20 overflow-hidden animate-panel-in">

            {/* ── Panel: Upload ── */}
            {panel === "upload" && (
              <>
                <div className="border-b border-slate-100 bg-gradient-to-r from-emerald-50 to-white px-6 py-4">
                  <div className="flex items-center gap-3">
                    <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-xl bg-emerald-100">
                      <svg className="h-5 w-5 text-emerald-600" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.5}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M19.5 14.25v-2.625a3.375 3.375 0 00-3.375-3.375h-1.5A1.125 1.125 0 0113.5 7.125v-1.5a3.375 3.375 0 00-3.375-3.375H8.25m6.75 12l-3-3m0 0l-3 3m3-3v6m-1.5-15H5.625c-.621 0-1.125.504-1.125 1.125v17.25c0 .621.504 1.125 1.125 1.125h12.75c.621 0 1.125-.504 1.125-1.125V11.25a9 9 0 00-9-9z"/>
                      </svg>
                    </div>
                    <div>
                      <p className="text-sm font-bold text-slate-800">Upload CDR File</p>
                      <p className="text-xs text-slate-500">Supports Ufone, Jazz, Zong &amp; Mobilink formats</p>
                    </div>
                  </div>
                </div>
                <div className="p-6">
                  <FileUpload onFileSelect={handleFileSelect} disabled={isLoading} />
                  {error && <ErrorBanner message={error} />}
                </div>
              </>
            )}

            {/* ── Panel: Process ── */}
            {panel === "process" && (
              <>
                <div className="border-b border-slate-100 bg-slate-50 px-6 py-3.5 flex items-center justify-between">
                  <p className="text-xs font-bold uppercase tracking-widest text-slate-500">Configure & Process</p>
                  <button onClick={handleReset} className="text-xs text-slate-400 hover:text-slate-600 transition-colors">
                    ← Change file
                  </button>
                </div>
                <div className="p-6 flex flex-col gap-5">
                  {/* File info */}
                  <div className="flex items-center gap-3 rounded-xl border border-slate-200 bg-slate-50 px-4 py-3 animate-item-in">
                    <div className="flex h-9 w-9 shrink-0 items-center justify-center rounded-lg bg-emerald-100">
                      <svg className="h-4 w-4 text-emerald-600" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.5}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>
                      </svg>
                    </div>
                    <div className="min-w-0 flex-1">
                      <p className="truncate text-sm font-semibold text-slate-800">{fileName}</p>
                      <p className="text-xs text-slate-400">{formatSize(fileSize)}</p>
                    </div>
                  </div>

                  <div className="animate-item-in" style={{ animationDelay: "0.07s" }}>
                    <OperatorSelector
                      value={selectedOperator}
                      detected={detectedOperator}
                      onChange={setSelectedOperator}
                      disabled={isLoading}
                    />
                  </div>

                  <button
                    onClick={handleProcess}
                    disabled={isLoading}
                    className="w-full rounded-xl bg-emerald-600 px-6 py-3.5 text-sm font-bold text-white
                               shadow-[0_4px_16px_rgba(5,150,105,0.4)]
                               hover:bg-emerald-700 hover:shadow-[0_4px_28px_rgba(5,150,105,0.65)] hover:-translate-y-0.5
                               active:scale-95 active:translate-y-0
                               transition-all duration-200
                               disabled:opacity-50 disabled:cursor-not-allowed
                               animate-item-in"
                    style={{ animationDelay: "0.14s" }}
                  >
                    Run Processing
                  </button>

                  {error && <ErrorBanner message={error} />}
                </div>
              </>
            )}

            {/* ── Panel: Done / Download ── */}
            {panel === "done" && resultSheets && (
              <>
                <div className="border-b border-emerald-100 bg-emerald-50 px-6 py-3.5 flex items-center justify-between">
                  <p className="text-xs font-bold uppercase tracking-widest text-emerald-700">Ready to Download</p>
                  <button onClick={handleReset} className="text-xs text-emerald-600 hover:text-emerald-800 transition-colors font-medium">
                    Process another file
                  </button>
                </div>
                <div className="p-6 flex flex-col gap-5">

                  {/* Stats */}
                  <div className="grid grid-cols-3 gap-3">
                    {[
                      { value: recordCount.toLocaleString(), label: "Records" },
                      { value: OUTPUT_SHEETS.length,         label: "Sheets"  },
                      { value: ".xlsx",                      label: "Format"  },
                    ].map(({ value, label }, i) => (
                      <div
                        key={label}
                        className="flex flex-col items-center justify-center rounded-xl border border-slate-100 bg-slate-50 py-4 gap-0.5 animate-stat-in"
                        style={{ animationDelay: `${i * 0.09}s` }}
                      >
                        <span className="text-xl font-extrabold text-emerald-600">{value}</span>
                        <span className="text-xs text-slate-500">{label}</span>
                      </div>
                    ))}
                  </div>

                  {/* Sheet list */}
                  <div className="flex flex-col gap-1.5">
                    {OUTPUT_SHEETS.map((name, i) => (
                      <div
                        key={name}
                        className="flex items-center gap-3 rounded-lg border border-slate-100 bg-slate-50 px-4 py-2.5 animate-item-in"
                        style={{ animationDelay: `${0.18 + i * 0.065}s` }}
                      >
                        <div className="h-1.5 w-1.5 rounded-full bg-emerald-400 shrink-0" />
                        <span className="text-sm text-slate-700">{name}</span>
                      </div>
                    ))}
                  </div>

                  {/* Download button — wrapper for item-in, button itself gets btn-glow */}
                  <div className="animate-item-in" style={{ animationDelay: "0.55s" }}>
                    <button
                      onClick={handleDownload}
                      className="flex w-full items-center justify-center gap-2 rounded-xl bg-emerald-600 px-6 py-4
                                 text-sm font-bold text-white animate-btn-glow
                                 hover:bg-emerald-700 hover:-translate-y-0.5
                                 active:scale-95 active:translate-y-0
                                 transition-transform duration-150"
                    >
                      <svg xmlns="http://www.w3.org/2000/svg" className="h-5 w-5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2.5}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M4 16v1a3 3 0 003 3h10a3 3 0 003-3v-1m-4-4l-4 4m0 0l-4-4m4 4V4"/>
                      </svg>
                      Download Processed File
                    </button>
                  </div>
                </div>
              </>
            )}

          </div>
        </div>
      </div>
    </main>
  );
}

function ErrorBanner({ message }: { message: string }) {
  return (
    <div className="flex items-start gap-3 rounded-xl border border-red-200 bg-red-50 px-4 py-3 mt-2 animate-item-in">
      <svg className="h-4 w-4 shrink-0 text-red-500 mt-0.5" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
        <path strokeLinecap="round" strokeLinejoin="round" d="M12 9v4m0 4h.01M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z"/>
      </svg>
      <p className="text-sm text-red-700">{message}</p>
    </div>
  );
}
