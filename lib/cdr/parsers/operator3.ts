import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR } from "../types";

// Column indices (0-based) for Zong's CDR format.
// NOTE: real header row is at index 5 — rows 0-4 are subscriber metadata.
const COL = {
  callType:    0,  // CALL_TYPE: "Call - Outgoing" | "Call - Incoming" | "Sms - Incoming" | "Sms - Outgoing"
  msisdn:      1,  // MSISDN — subject number (aParty)
  startDt:     2,  // STRT_TM — "MM/DD/YYYY HH:MM:SS" 24-hour
  bNumber:     3,  // BNUMBER — other party (may have leading 0 — must stay string)
  mins:        4,  // MINS — duration minutes
  secs:        5,  // SECS — duration seconds; total = MINS*60 + SECS
  lacId:       6,  // LAC_ID → lac
  cellId:      7,  // CELL_ID → cid
  imei:        8,  // IMEI (15-digit string; no IMSI in Zong CDR)
  siteAddress: 9,  // SITE_ADDRESS → loc
  lng:         10, // LNG → lng  (note: LNG before LAT in Zong)
  lat:         11, // LAT → lat
} as const;

// Lowercase-trimmed header values used by the auto-detector.
// The detector scans multiple rows, so it will find these on row 5.
export const OPERATOR3_HEADERS: string[] = [
  "call_type",
  "msisdn",
  "strt_tm",
  "bnumber",
  "mins",
  "secs",
  "lac_id",
  "cell_id",
  "imei",
  "site_address",
  "lng",
  "lat",
];

/**
 * Locate the actual header row (row 5 in practice, but scanned dynamically).
 * Zong files have 4 rows of subscriber metadata before the column headers.
 */
function findDataStartRow(sheet: SheetData): number {
  for (let i = 0; i < Math.min(20, sheet.length); i++) {
    const first = String(sheet[i]?.[0] ?? "").toUpperCase().trim();
    if (first === "CALL_TYPE") return i + 1; // data begins on the next row
  }
  return 1; // fallback: treat row 0 as header
}

/**
 * Map Zong CALL_TYPE strings to normalised callType values.
 *   "Call - Outgoing" → "outgoing"
 *   "Call - Incoming" → "incoming"
 *   "Sms - Incoming"  → "incoming_sms"
 *   "Sms - Outgoing"  → "outgoing_sms"
 */
function normalizeCallType(raw: string | number | boolean | null): string {
  const s = String(raw ?? "").trim();
  switch (s) {
    case "Call - Outgoing": return "outgoing";
    case "Call - Incoming": return "incoming";
    case "Sms - Incoming":  return "incoming_sms";
    case "Sms - Outgoing":  return "outgoing_sms";
    default:                return s.toLowerCase().replace(/\s+/g, "_");
  }
}

/**
 * Parse Zong datetime: "MM/DD/YYYY HH:MM:SS" (24-hour, no AM/PM).
 * Also handles Excel serial numbers from .xlsx date cells.
 */
function normalizeDateTime(raw: string | number | boolean | null): string {
  if (raw === null || raw === undefined || raw === "") return "";

  if (typeof raw === "number") {
    const ms = Math.round((raw - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().slice(0, 19);
  }

  const s = String(raw).trim();
  // "04/01/2025 10:10:14" — MM/DD/YYYY HH:MM:SS
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})\s+(\d{1,2}):(\d{2}):(\d{2})$/);
  if (m) {
    const [, mm, dd, yyyy, h, min, sec] = m;
    return `${yyyy}-${mm.padStart(2, "0")}-${dd.padStart(2, "0")}T${h.padStart(2, "0")}:${min}:${sec}`;
  }

  return s;
}

/**
 * Duration in seconds from separate MINS and SECS columns.
 * Returns null for SMS records.
 */
function normalizeDuration(
  rawMins: string | number | boolean | null,
  rawSecs: string | number | boolean | null,
  callType: string,
): number | null {
  if (callType.includes("sms")) return null;
  const m = Number(rawMins ?? 0);
  const s = Number(rawSecs ?? 0);
  if (isNaN(m) || isNaN(s)) return null;
  return m * 60 + s;
}

/**
 * Safe integer coercion. Handles string integers like "30905".
 * Returns 0 correctly (not null) for zero values.
 */
function toInt(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  const n = typeof raw === "number" ? Math.round(raw) : parseInt(String(raw), 10);
  return isNaN(n) ? null : n;
}

/**
 * Truncate (not round) a coordinate string to 4 decimal places.
 */
function truncate4dp(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  const s = typeof raw === "number" ? raw.toFixed(10) : String(raw).trim();
  const [intPart, decPart = ""] = s.split(".");
  const result = parseFloat(`${intPart}.${(decPart + "0000").slice(0, 4)}`);
  return isNaN(result) ? null : result;
}

export function parseOperator3(sheet: SheetData): NormalizedCDR[] {
  const records: NormalizedCDR[] = [];
  const dataStart = findDataStartRow(sheet);

  for (let i = dataStart; i < sheet.length; i++) {
    const row = sheet[i];
    if (!row || row.every((c) => c === null || c === "")) continue;

    const callType = normalizeCallType(row[COL.callType]);

    records.push({
      callType,
      aParty:   String(row[COL.msisdn]      ?? "").trim(),
      // BNUMBER kept as string — leading zeros (e.g. "03119578387") must be preserved
      bParty:   String(row[COL.bNumber]     ?? "").trim(),
      datetime: normalizeDateTime(row[COL.startDt]),
      duration: normalizeDuration(row[COL.mins], row[COL.secs], callType),
      imsi:     "",  // Zong CDR does not include IMSI
      imei:     String(row[COL.imei]        ?? "").trim(),
      lac:      toInt(row[COL.lacId]),
      cid:      toInt(row[COL.cellId]),
      loc:      String(row[COL.siteAddress] ?? "").trim(),
      // Zong columns are LNG (10) then LAT (11) — opposite of the usual order
      lat:      truncate4dp(row[COL.lat]),
      lng:      truncate4dp(row[COL.lng]),
    });
  }

  return records;
}
