import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR } from "../types";

// Column indices (0-based) for Telenor's CDR format
const COL = {
  msisdn:        0,  // MSISDN — subject number (aParty)
  callOrgNum:    1,  // call_org_num — originating number (bParty for INCOMING)
  callDialedNum: 2,  // CALL_DIALED_NUM — dialed number (bParty for OUTGOING/DATA)
  imsi:          3,  // IMSI
  imei:          4,  // IMEI
  startDt:       5,  // CALL_START_DT_TM
  endDt:         6,  // CALL_END_DT_TM — used as duration fallback for voice calls
  direction:     7,  // INBOUND_OUTBOUND_IND: "INCOMING" | "OUTGOING" | "DATA"
  netVolume:     8,  // Call_Network_Volume: seconds for VOLTE calls, bytes for GPRS
  lacId:         9,  // Lac_Id → lac
  // siteId:    10,  // Site_Id — no matching NormalizedCDR field
  cellSiteId:   11,  // Cell_SITE_ID → cid
  lat:          12,  // lat
  lng:          13,  // longitude
  callTypeSrc:  14,  // CALL_TYPE: "GPRS" | "VOLTE" | "SMS"
  location:     15,  // location → loc
} as const;

// Lowercase-trimmed header values used by the auto-detector
export const OPERATOR2_HEADERS: string[] = [
  "msisdn",
  "call_org_num",
  "call_dialed_num",
  "imsi",
  "imei",
  "call_start_dt_tm",
  "call_end_dt_tm",
  "inbound_outbound_ind",
  "call_network_volume",
  "lac_id",
  "site_id",
  "cell_site_id",
  "lat",
  "longitude",
  "call_type",
  "location",
];

/**
 * Map INBOUND_OUTBOUND_IND + CALL_TYPE → normalised callType string.
 *   GPRS  (DATA)           → "data"
 *   SMS   + INCOMING       → "incoming_sms"
 *   SMS   + OUTGOING       → "outgoing_sms"
 *   VOLTE + INCOMING       → "incoming"
 *   VOLTE + OUTGOING/other → "outgoing"
 */
function normalizeCallType(direction: string, type: string): string {
  const t   = type.toLowerCase().trim();
  const dir = direction.toLowerCase().trim();
  if (t === "gprs") return "data";
  if (t === "sms")  return dir === "incoming" ? "incoming_sms" : "outgoing_sms";
  // VOLTE or any other voice technology
  return dir === "incoming" ? "incoming" : "outgoing";
}

/**
 * Parse Telenor datetime.
 * Primary format (CSV/xlsx string): "YYYY-MM-DD HH:MM:SS" — space-separated, 24-hour.
 * Fallback: Excel serial number (days since 1899-12-30) for date cells in .xlsx files.
 */
function normalizeDateTime(raw: string | number | boolean | null): string {
  if (raw === null || raw === undefined || raw === "") return "";

  if (typeof raw === "number") {
    const ms = Math.round((raw - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().slice(0, 19);
  }

  const s = String(raw).trim();

  // "2025-10-01 21:17:47" → "2025-10-01T21:17:47"
  const m = s.match(/^(\d{4}-\d{2}-\d{2})\s+(\d{2}:\d{2}:\d{2})$/);
  if (m) return `${m[1]}T${m[2]}`;

  return s;
}

/**
 * Convert IMSI / IMEI cells to their full integer string.
 * xlsx may parse large numbers in scientific notation (e.g. 4.1E+14);
 * Math.round produces the correct integer within JS's safe-integer range.
 * Non-numeric values (e.g. "10GB FREE" in bParty) pass through as-is.
 */
function numericId(raw: string | number | boolean | null): string {
  if (raw === null || raw === "") return "";
  if (typeof raw === "number") return Math.round(raw).toString();
  return String(raw).trim();
}

/**
 * Safe integer coercion — correctly returns 0 (unlike `n || null`).
 * Handles float strings like "0.0", "450.0" that Telenor writes for Lac_Id / Site_Id.
 */
function toInt(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  const n = typeof raw === "number"
    ? Math.round(raw)
    : parseInt(String(raw), 10);
  return isNaN(n) ? null : n;
}

/**
 * Truncate (not round) a coordinate to 4 decimal places.
 * Works on both number and string inputs.
 */
function truncate4dp(raw: string | number | boolean | null): number | null {
  if (raw === null || raw === "" || raw === undefined) return null;
  // toFixed(10) avoids scientific notation for small differences
  const s = typeof raw === "number" ? raw.toFixed(10) : String(raw).trim();
  const [intPart, decPart = ""] = s.split(".");
  const result = parseFloat(`${intPart}.${(decPart + "0000").slice(0, 4)}`);
  return isNaN(result) ? null : result;
}

/**
 * Duration in seconds for voice calls; null for data and SMS.
 *
 * Primary source: Call_Network_Volume (Telenor stores call seconds here for VOLTE).
 * Fallback: CALL_END_DT_TM − CALL_START_DT_TM, used when Call_Network_Volume is
 * absent or unparseable — ensures duration is always populated for voice records.
 */
function normalizeDuration(
  raw: string | number | boolean | null,
  callType: string,
  startIso: string,
  rawEnd: string | number | boolean | null,
): number | null {
  if (callType === "data" || callType.includes("sms")) return null;

  // Primary: Call_Network_Volume
  if (raw !== null && raw !== "" && raw !== undefined) {
    const n = Number(raw);
    if (!isNaN(n)) return Math.round(n);
  }

  // Fallback: derive from CALL_END_DT_TM − CALL_START_DT_TM
  const endIso = normalizeDateTime(rawEnd);
  if (startIso && endIso) {
    const diff = Math.round(
      (new Date(endIso).getTime() - new Date(startIso).getTime()) / 1000
    );
    return isNaN(diff) || diff < 0 ? null : diff;
  }

  return null;
}

export function parseOperator2(sheet: SheetData): NormalizedCDR[] {
  const records: NormalizedCDR[] = [];

  for (let i = 1; i < sheet.length; i++) {
    const row = sheet[i];
    if (!row || row.every((c) => c === null || c === "")) continue;

    const direction   = String(row[COL.direction]   ?? "").trim();
    const callTypeSrc = String(row[COL.callTypeSrc] ?? "").trim();
    const callType    = normalizeCallType(direction, callTypeSrc);
    const datetime    = normalizeDateTime(row[COL.startDt]);

    // bParty:
    //   INCOMING → call_org_num (who called the subject; may be a service name like "10GB FREE")
    //   OUTGOING → CALL_DIALED_NUM (the number the subject called)
    //   DATA     → CALL_DIALED_NUM (= "internet" for GPRS sessions)
    const bParty =
      direction.toUpperCase() === "INCOMING"
        ? numericId(row[COL.callOrgNum])
        : String(row[COL.callDialedNum] ?? "").trim();

    records.push({
      callType,
      aParty:   numericId(row[COL.msisdn]),
      bParty,
      datetime,
      duration: normalizeDuration(row[COL.netVolume], callType, datetime, row[COL.endDt]),
      imsi:     numericId(row[COL.imsi]),
      imei:     numericId(row[COL.imei]),
      lac:      toInt(row[COL.lacId]),
      cid:      toInt(row[COL.cellSiteId]),
      loc:      String(row[COL.location] ?? "").trim(),
      lat:      truncate4dp(row[COL.lat]),
      lng:      truncate4dp(row[COL.lng]),
    });
  }

  return records;
}
