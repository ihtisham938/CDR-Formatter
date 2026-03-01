import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR } from "../types";

// Column indices (0-based) for Operator 1's CDR format
const COL = {
  callType:     0,
  aParty:       1,
  bParty:       2,
  datetime:     3,
  duration:     4,
  cellId:       5,
  imsi:         6,
  imei:         7,
  siteLocation: 8,
} as const;

// Lowercase-trimmed header values used by the auto-detector
export const OPERATOR1_HEADERS = [
  "calltype",
  "aparty",
  "bparty",
  "datetime",
  "duration",
  "cellid",
  "imsi",
  "imei",
  "sitelocation",
];

function normalizeCallType(raw: string | number | boolean | null): string {
  const s = String(raw ?? "").toLowerCase().trim().replace(/\s+/g, "_");
  switch (s) {
    case "incoming":     return "incoming";
    case "incoming_sms": return "incoming_sms";
    case "outgoing":     return "outgoing";
    case "outgoing_sms": return "outgoing_sms";
    default:             return s;
  }
}

function normalizeDateTime(raw: string | number | boolean | null): string {
  if (raw === null || raw === undefined || raw === "") return "";

  // xlsx delivers date-formatted cells as Excel serial numbers (days since 1899-12-30)
  if (typeof raw === "number") {
    const ms = Math.round((raw - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().slice(0, 19); // "2024-03-15T14:32:00"
  }

  const s = String(raw).trim();

  // Handle "MM/DD/YYYY HH:MM:SS AM/PM" format (Operator 1 string format)
  const match = s.match(
    /^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})\s*(AM|PM)$/i
  );
  if (match) {
    const [, mm, dd, yyyy, rawH, min, sec, meridiem] = match;
    let h = parseInt(rawH, 10);
    if (meridiem.toUpperCase() === "AM" && h === 12) h = 0;
    if (meridiem.toUpperCase() === "PM" && h !== 12) h += 12;
    return `${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}T${String(h).padStart(2, "0")}:${min}:${sec}`;
  }

  return s;
}

function normalizeDuration(
  raw: string | number | boolean | null,
  callType: string
): number | null {
  if (callType.includes("sms")) return null;
  if (raw === null || raw === "" || raw === undefined) return null;
  const n = Number(raw);
  return isNaN(n) ? null : n;
}

/**
 * Decode a 4-character hex string stored in little-endian nibble order.
 * e.g. "5818" → reverse → "8185" → 0x8185 → 33157
 */
function decodeHexField(hex: string): number | null {
  if (!hex || hex.length !== 4) return null;
  const reversed = hex.split("").reverse().join("");
  const val = parseInt(reversed, 16);
  return isNaN(val) ? null : val;
}

/**
 * Decode an 8-character cellId into LAC (first 4 hex chars) and CID (last 4 hex chars).
 * Each field is stored reversed: "A2205818" → LAC=022A=554, CID=8185=33157
 */
function parseCellId(raw: string | number | boolean | null): { lac: number | null; cid: number | null } {
  const s = String(raw ?? "").trim().toUpperCase();
  if (s.length < 8) return { lac: null, cid: null };
  return {
    lac: decodeHexField(s.slice(0, 4)),
    cid: decodeHexField(s.slice(4, 8)),
  };
}

/**
 * Truncate a float string to 4 decimal places (no rounding).
 * e.g. "73.270197" → 73.2701
 */
function truncate4dp(s: string): number {
  const [intPart, decPart = ""] = s.trim().split(".");
  const truncDec = (decPart + "0000").slice(0, 4);
  return parseFloat(`${intPart}.${truncDec}`);
}

/**
 * Parse SiteLocation field: "Tower Name|lat|lng"
 * Returns loc, lat, lng; all null if the field is empty or malformed.
 */
function parseSiteLocation(raw: string | number | boolean | null): {
  loc: string;
  lat: number | null;
  lng: number | null;
} {
  const s = String(raw ?? "").trim();
  const parts = s.split("|");
  if (parts.length < 3) return { loc: s, lat: null, lng: null };
  return {
    loc: parts[0].trim(),
    lat: truncate4dp(parts[1]),
    lng: truncate4dp(parts[2]),
  };
}

function cell(row: (string | number | boolean | null)[], col: number) {
  return row[col] ?? null;
}

export function parseOperator1(sheet: SheetData): NormalizedCDR[] {
  const records: NormalizedCDR[] = [];

  for (let i = 1; i < sheet.length; i++) {
    const row = sheet[i];
    if (!row || row.every((c) => c === null || c === "")) continue;

    const callType = normalizeCallType(cell(row, COL.callType));
    const { lac, cid } = parseCellId(cell(row, COL.cellId));
    const { loc, lat, lng } = parseSiteLocation(cell(row, COL.siteLocation));

    records.push({
      callType,
      aParty:   String(cell(row, COL.aParty) ?? "").trim(),
      bParty:   String(cell(row, COL.bParty) ?? "").trim(),
      datetime: normalizeDateTime(cell(row, COL.datetime)),
      duration: normalizeDuration(cell(row, COL.duration), callType),
      imsi:     String(cell(row, COL.imsi)  ?? "").trim(),
      imei:     String(cell(row, COL.imei)  ?? "").trim(),
      lac,
      cid,
      loc,
      lat,
      lng,
    });
  }

  return records;
}
