/**
 * Styled Excel writer.
 * Uses xlsx-js-style (a SheetJS fork) to apply header background colours,
 * bold fonts, and column widths that match the reference output format.
 *
 * Reading is still handled by the plain xlsx library in lib/excel.ts.
 */

// eslint-disable-next-line @typescript-eslint/no-require-imports
const XS = require("xlsx-js-style") as typeof import("xlsx");

import type { SheetData } from "./excel";

// ── Header fill colours ───────────────────────────────────────────────────────

const HEADER_COLOR: Record<string, string> = {
  "CDR Data":         "87CEEB",  // sky blue
  "Summary":          "FFD700",  // gold
  "IMEI Summary":     "87CEEB",
  "Location Summary": "87CEEB",
  "Addresses":        "87CEEB",
};

// ── Column widths (wch = character-width units, matching the reference file) ──

const COL_WIDTHS: Record<string, number[]> = {
  //                   A      B      IMEI   TYPE   DATE   TIME   DUR   LAC   CID    LOC    LAT    LNG    Dist   Dir
  "CDR Data":         [12.36, 21.82, 17.09, 12.36, 12.36, 10.09, 6.36, 6.55, 6.55, 98.55, 21.82, 20.64, 21.82, 13.55],
  //                   A      B      IC    ISMS   OG    OSMS  Total  IC(m)  OG(m) TotMin  First  Last   Days   Locs
  "Summary":          [12.36, 12.36,  5.27, 7.73,  5.27, 7.73,  8.82, 17.09, 17.09, 18.27, 14.64, 13.55, 14.64, 20.55],
  //                   IMEI   OG    ISMS   IC    OSMS  Total  TotDur First  Last   Days
  "IMEI Summary":     [17.09, 5.27,  7.73,  5.27, 7.73,  8.82, 19.36, 13.55, 12.36, 13.55],
  //                   Loc    IC    ISMS   OG    OSMS  Total  First  Last   T_Loc  T_Days
  "Location Summary": [98.55, 5.27,  7.73,  5.27, 7.73,  8.82, 14.64, 13.55, 15.82, 10.00],
  //                   B(Sub) Total  Dur    First  Last   Days   Name   CNIC   Addr
  "Addresses":        [14.55, 11.55, 14.55, 14.55, 14.55, 11.55, 19.55, 19.55, 29.55],
};

// ── Helpers ───────────────────────────────────────────────────────────────────

/** Convert a 0-based column index to an Excel column letter (A, B, …, Z, AA, …) */
function colLetter(idx: number): string {
  let s = "";
  let n = idx + 1;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

// ── Style applicator ──────────────────────────────────────────────────────────

function applyStyles(
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  ws: any,
  sheetName: string,
): void {
  const fgRgb   = HEADER_COLOR[sheetName] ?? "87CEEB";
  const hdrStyle = {
    fill:      { patternType: "solid", fgColor: { rgb: fgRgb }, bgColor: { rgb: "000000" } },
    font:      { bold: true, sz: 11, name: "Calibri" },
    alignment: { horizontal: "center", vertical: "center" },
  };

  // Apply header style to every cell in row 1
  const ref   = XS.utils.decode_range(ws["!ref"] ?? "A1");
  const nCols = ref.e.c + 1;
  for (let c = 0; c < nCols; c++) {
    const addr = `${colLetter(c)}1`;
    if (ws[addr]) ws[addr].s = hdrStyle;
  }

  // Column widths
  const widths = COL_WIDTHS[sheetName];
  if (widths) {
    ws["!cols"] = widths.map((wch) => ({ wch }));
  }

  // Freeze the header row so it stays visible while scrolling
  ws["!freeze"] = { xSplit: 0, ySplit: 1, topLeftCell: "A2", state: "frozen" };
}

// ── Public API ────────────────────────────────────────────────────────────────

export function writeStyledExcelFile(
  sheets: Record<string, SheetData>,
  sheetOrder?: string[],
): Blob {
  const wb   = XS.utils.book_new();
  const names = sheetOrder ?? Object.keys(sheets);

  names.forEach((name) => {
    const ws = XS.utils.aoa_to_sheet(sheets[name]);
    applyStyles(ws, name);
    XS.utils.book_append_sheet(wb, ws, name);
  });

  const buffer = XS.write(wb, { type: "array", bookType: "xlsx", cellStyles: true });
  return new Blob([buffer], {
    type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  });
}
