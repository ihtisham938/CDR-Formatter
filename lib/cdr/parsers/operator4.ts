import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR } from "../types";

// Column indices (0-based) for Ufone's CDR format
const COL = {
  imei:            0,  // IMEI — 15-digit number
  imsi:            1,  // IMSI — 15-digit number
  aNumber:         2,  // A Number — subject (aParty)
  bNumber:         3,  // B Number — other party (number or hex SMS string)
  startTime:       4,  // Start Time — Excel serial number (days since 1899-12-30)
  // endTime:      5,  // End Time — not used; duration is a direct column
  // serviceProvider: 6, // Service Provider — not mapped to NormalizedCDR
  type:            7,  // Type — "VOICE" | "DATA" | "SMS"
  direction:       8,  // Direction — "INCOMING" | "OUTGOING"
  location:        9,  // Location → loc
  cellId:          10, // Cell Id → cid  (no separate LAC column in Ufone CDR)
  // cellSector:   11, // Cell Sector — not in NormalizedCDR
  latitude:        12, // Latitude → lat
  longitude:       13, // Longitude → lng
  duration:        14, // Duration — seconds (direct integer)
} as const;

// Lowercase-trimmed header values used by the auto-detector
export const OPERATOR4_HEADERS: string[] = [
  "imei",
  "imsi",
  "a number",
  "b number",
  "start time",
  "end time",
  "service provider",
  "type",
  "direction",
  "location",
  "cell id",
  "cell sector",
  "latitude",
  "longitude",
  "duration",
];

/**
 * Map Ufone Type + Direction → normalised callType string.
 *   DATA  + any       → "data"
 *   VOICE + INCOMING  → "incoming"
 *   VOICE + OUTGOING  → "outgoing"
 *   SMS   + INCOMING  → "incoming_sms"
 *   SMS   + OUTGOING  → "outgoing_sms"
 */
function normalizeCallType(type: string, direction: string): string {
  const t   = type.toLowerCase().trim();
  const dir = direction.toLowerCase().trim();
  if (t === "data") return "data";
  if (t === "sms")  return dir === "incoming" ? "incoming_sms" : "outgoing_sms";
  // VOICE
  return dir === "incoming" ? "incoming" : "outgoing";
}

/**
 * Convert an Excel serial number to ISO-8601 "YYYY-MM-DDTHH:MM:SS".
 * Ufone stores Start Time as a float (days since 1899-12-30).
 * Non-numeric values are returned as-is.
 */
function normalizeDateTime(raw: string | number | boolean | null): string {
  if (raw === null || raw === undefined || raw === "") return "";
  if (typeof raw === "number") {
    const ms = Math.round((raw - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().slice(0, 19);
  }
  return String(raw).trim();
}

/**
 * Convert a large numeric ID (IMEI, IMSI, A/B Number) to its full integer string.
 * xlsx reads 15-digit integers as JS numbers; Math.round avoids float artefacts.
 * Non-numeric values (e.g. hex SMS strings in B Number) pass through as-is.
 */
function numericId(raw: string | number | boolean | null): string {
  if (raw === null || raw === "") return "";
  if (typeof raw === "number") return Math.round(raw).toString();
  return String(raw).trim();
}

/**
 * Safe integer coercion — returns 0 correctly (unlike `n || null`).
 */
function toInt(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  const n = typeof raw === "number" ? Math.round(raw) : parseInt(String(raw), 10);
  return isNaN(n) ? null : n;
}

/**
 * Truncate (not round) a coordinate to 4 decimal places.
 */
function truncate4dp(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  const s = typeof raw === "number" ? raw.toFixed(10) : String(raw).trim();
  const [intPart, decPart = ""] = s.split(".");
  const result = parseFloat(`${intPart}.${(decPart + "0000").slice(0, 4)}`);
  return isNaN(result) ? null : result;
}

/**
 * Duration in seconds for voice and data calls; null for SMS.
 * Ufone provides duration as a direct integer column (may be 0 for missed calls).
 */
function normalizeDuration(
  raw: string | number | boolean | null,
  callType: string,
): number | null {
  if (callType.includes("sms")) return null;
  if (raw === null || raw === "" || raw === undefined) return null;
  const n = Number(raw);
  return isNaN(n) ? null : Math.round(n);
}

export function parseOperator4(sheet: SheetData): NormalizedCDR[] {
  const records: NormalizedCDR[] = [];

  // Row 0 is the header; data starts at row 1
  for (let i = 1; i < sheet.length; i++) {
    const row = sheet[i];
    if (!row || row.every((c) => c === null || c === "")) continue;

    const type      = String(row[COL.type]      ?? "").trim();
    const direction = String(row[COL.direction] ?? "").trim();
    const callType  = normalizeCallType(type, direction);

    records.push({
      callType,
      aParty:   numericId(row[COL.aNumber]),
      bParty:   numericId(row[COL.bNumber]),
      datetime: normalizeDateTime(row[COL.startTime]),
      duration: normalizeDuration(row[COL.duration], callType),
      imsi:     numericId(row[COL.imsi]),
      imei:     numericId(row[COL.imei]),
      lac:      null,  // Ufone CDR has no LAC column
      cid:      toInt(row[COL.cellId]),
      loc:      String(row[COL.location] ?? "").trim(),
      lat:      truncate4dp(row[COL.latitude]),
      lng:      truncate4dp(row[COL.longitude]),
    });
  }

  return records;
}
