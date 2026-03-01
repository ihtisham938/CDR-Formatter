"use client";

import { useState } from "react";
import type { SheetData } from "@/lib/excel";

interface Props {
  sheets: Record<string, SheetData>;
}

export default function SheetPreview({ sheets }: Props) {
  const sheetNames = Object.keys(sheets);
  const [active, setActive] = useState(sheetNames[0] ?? "");

  if (sheetNames.length === 0) return null;

  const rows = sheets[active] ?? [];
  const preview = rows.slice(0, 50); // show first 50 rows

  return (
    <div className="flex flex-col gap-3">
      {/* Sheet tabs */}
      {sheetNames.length > 1 && (
        <div className="flex gap-2 flex-wrap">
          {sheetNames.map((name) => (
            <button
              key={name}
              onClick={() => setActive(name)}
              className={`px-3 py-1 rounded-full text-sm font-medium border transition-colors ${
                active === name
                  ? "bg-green-600 text-white border-green-600"
                  : "bg-white text-gray-600 border-gray-300 hover:border-green-400"
              }`}
            >
              {name}
            </button>
          ))}
        </div>
      )}

      {/* Table */}
      <div className="overflow-auto rounded-lg border border-gray-200 max-h-80">
        <table className="min-w-full text-xs">
          <tbody>
            {preview.map((row, ri) => (
              <tr
                key={ri}
                className={ri === 0 ? "bg-gray-100 font-semibold" : "even:bg-gray-50"}
              >
                {(row as (string | number | boolean | null)[]).map((cell, ci) => (
                  <td
                    key={ci}
                    className="px-3 py-1.5 border-b border-r border-gray-200 whitespace-nowrap"
                  >
                    {cell !== null && cell !== undefined ? String(cell) : ""}
                  </td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
        {rows.length > 50 && (
          <p className="text-center text-xs text-gray-400 py-2">
            Showing 50 of {rows.length} rows
          </p>
        )}
      </div>
    </div>
  );
}
