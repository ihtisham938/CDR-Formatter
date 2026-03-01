"use client";

import type { OperatorId } from "@/lib/cdr/types";
import { OPERATOR_REGISTRY } from "@/lib/cdr/parsers";

interface Props {
  value: OperatorId | null;
  detected: OperatorId | null;
  onChange: (id: OperatorId | null) => void;
  disabled?: boolean;
}

export default function OperatorSelector({
  value,
  detected,
  onChange,
  disabled = false,
}: Props) {
  const handleChange = (e: React.ChangeEvent<HTMLSelectElement>) => {
    const v = e.target.value;
    onChange(v === "" ? null : (v as OperatorId));
  };

  const detectedLabel =
    detected
      ? OPERATOR_REGISTRY.find((o) => o.id === detected)?.label ?? detected
      : null;

  return (
    <div className="flex flex-col gap-2">
      <div className="flex items-center justify-between">
        <label className="text-sm font-semibold text-slate-700">Operator</label>
        {detectedLabel && value === null && (
          <span className="inline-flex items-center gap-1.5 rounded-full bg-emerald-100 px-2.5 py-1 text-xs font-medium text-emerald-700">
            <span className="h-1.5 w-1.5 rounded-full bg-emerald-500 animate-pulse" />
            Auto-detected: {detectedLabel}
          </span>
        )}
        {value !== null && (
          <span className="inline-flex items-center gap-1.5 rounded-full bg-blue-100 px-2.5 py-1 text-xs font-medium text-blue-700">
            <span className="h-1.5 w-1.5 rounded-full bg-blue-500" />
            Manual override
          </span>
        )}
      </div>

      <div className="relative">
        <select
          value={value ?? ""}
          onChange={handleChange}
          disabled={disabled}
          className="
            w-full appearance-none rounded-xl border border-slate-200 bg-white
            px-4 py-2.5 pr-10 text-sm text-slate-800 shadow-sm
            focus:outline-none focus:ring-2 focus:ring-emerald-500 focus:border-transparent
            disabled:opacity-50 disabled:cursor-not-allowed
            transition-all
          "
        >
          <option value="">
            {detectedLabel
              ? `Auto-detect — ${detectedLabel}`
              : "Auto-detect (upload a file first)"}
          </option>
          {OPERATOR_REGISTRY.map((op) => (
            <option key={op.id} value={op.id}>
              {op.label}
            </option>
          ))}
        </select>

        {/* Custom chevron */}
        <div className="pointer-events-none absolute inset-y-0 right-3 flex items-center">
          <svg className="h-4 w-4 text-slate-400" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
            <path strokeLinecap="round" strokeLinejoin="round" d="M19 9l-7 7-7-7" />
          </svg>
        </div>
      </div>

      {value === null && detected === null && (
        <div className="flex items-center gap-2 rounded-lg bg-amber-50 border border-amber-200 px-3 py-2">
          <svg className="h-4 w-4 shrink-0 text-amber-500" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
            <path strokeLinecap="round" strokeLinejoin="round" d="M12 9v4m0 4h.01M10.29 3.86L1.82 18a2 2 0 001.71 3h16.94a2 2 0 001.71-3L13.71 3.86a2 2 0 00-3.42 0z" />
          </svg>
          <p className="text-xs text-amber-700 font-medium">
            Could not auto-detect operator — please select one manually.
          </p>
        </div>
      )}
    </div>
  );
}
