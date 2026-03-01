import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR } from "./types";

// ── Call type abbreviations ───────────────────────────────────────────────────

const CALLTYPE_ABBR: Record<string, string> = {
  incoming:     "IC",
  incoming_sms: "ISMS",
  outgoing:     "OG",
  outgoing_sms: "OSMS",
};

function abbreviateCallType(callType: string): string {
  return CALLTYPE_ABBR[callType] ?? callType.toUpperCase();
}

// ── A Party formatting ────────────────────────────────────────────────────────

/**
 * Strip the "92" Pakistan country code prefix from the A Party number and
 * return as a numeric value (matching the output format).
 */
function formatAParty(raw: string): string | number {
  const s = raw.trim();
  const local = s.startsWith("92") ? s.slice(2) : s;
  const n = Number(local);
  return isNaN(n) || local === "" ? local : n;
}

// ── IMEI formatting ───────────────────────────────────────────────────────────

/**
 * Strip the last check digit from the 15-digit IMEI, returning a 14-digit number.
 */
function formatImei(raw: string): number | string {
  const s = raw.trim().slice(0, 14);
  const n = parseInt(s, 10);
  return isNaN(n) ? s : n;
}

// ── Distance / Direction ─────────────────────────────────────────────────────

function haversineKm(lat1: number, lng1: number, lat2: number, lng2: number): number {
  const R = 6371;
  const dLat = (lat2 - lat1) * Math.PI / 180;
  const dLng = (lng2 - lng1) * Math.PI / 180;
  const a =
    Math.sin(dLat / 2) ** 2 +
    Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
    Math.sin(dLng / 2) ** 2;
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return Math.round(R * c * 100) / 100;
}

function getDirection(lat1: number, lng1: number, lat2: number, lng2: number): string {
  const dLat = lat2 - lat1;
  const dLng = lng2 - lng1;
  if (dLat > 0) return "North";
  if (dLat < 0) return "South";
  if (dLng > 0) return "East";
  if (dLng < 0) return "West";
  return "-";
}

// ── Sheet builders ────────────────────────────────────────────────────────────

const CDR_HEADERS = [
  "A", "B", "IMEI", "CALLTYPE", "DATE", "TIME",
  "DUR", "LAC", "CID", "LOC", "LAT", "LNG",
  "Distance Covered", "Direction",
];

function buildCdrDataSheet(records: NormalizedCDR[]): SheetData {
  const rows: SheetData = [CDR_HEADERS];

  let prevLat: number | null = null;
  let prevLng: number | null = null;

  for (const rec of records) {
    const [datePart, timePart] = rec.datetime.split("T");

    // Distance Covered and Direction vs previous row
    let distance: number | null = null;
    let direction = "-";

    if (prevLat !== null && prevLng !== null && rec.lat !== null && rec.lng !== null) {
      if (rec.lat === prevLat && rec.lng === prevLng) {
        distance = 0;
        direction = "-";
      } else {
        distance = haversineKm(prevLat, prevLng, rec.lat, rec.lng);
        direction = getDirection(prevLat, prevLng, rec.lat, rec.lng);
      }
    }

    rows.push([
      formatAParty(rec.aParty),
      rec.bParty,
      formatImei(rec.imei),
      abbreviateCallType(rec.callType),
      datePart   ?? "",
      timePart   ?? "",
      rec.duration ?? 0,
      rec.lac,
      rec.cid,
      rec.loc,
      rec.lat,
      rec.lng,
      distance,
      direction,
    ]);

    prevLat = rec.lat;
    prevLng = rec.lng;
  }

  return rows;
}

// ── Summary sheet ─────────────────────────────────────────────────────────────

const SUMMARY_HEADERS = [
  "A", "B", "IC", "ISMS", "OG", "OSMS", "Total",
  "IC (Minutes)", "OG (Minutes)", "Total Minutes",
  "First Call", "Last Call", "Total Days", "Total Locations",
];

function buildSummarySheet(records: NormalizedCDR[]): SheetData {
  // Group records by B party
  const groups = new Map<string, NormalizedCDR[]>();
  for (const rec of records) {
    const key = rec.bParty;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(rec);
  }

  const summaryRows: {
    aParty: string | number;
    bParty: string | number;
    ic: number; isms: number; og: number; osms: number;
    icMin: number; ogMin: number;
    firstCall: string; lastCall: string;
    totalDays: number; totalLocs: number;
  }[] = [];

  for (const [bParty, recs] of groups) {
    const ic   = recs.filter(r => r.callType === "incoming");
    const isms = recs.filter(r => r.callType === "incoming_sms");
    const og   = recs.filter(r => r.callType === "outgoing");
    const osms = recs.filter(r => r.callType === "outgoing_sms");

    const icMin  = Math.round(ic.reduce((s, r)  => s + (r.duration ?? 0), 0) / 60);
    const ogMin  = Math.round(og.reduce((s, r)  => s + (r.duration ?? 0), 0) / 60);

    const dates  = [...new Set(recs.map(r => r.datetime.split("T")[0]).filter(Boolean))].sort();
    const locs   = new Set(recs.map(r => r.loc).filter(Boolean));

    const aParty = formatAParty(recs[0].aParty);
    const bNum   = Number(bParty);
    const bOut   = isNaN(bNum) ? bParty : bNum;

    summaryRows.push({
      aParty,
      bParty:    bOut,
      ic:        ic.length,
      isms:      isms.length,
      og:        og.length,
      osms:      osms.length,
      icMin,
      ogMin,
      firstCall: dates[0] ?? "",
      lastCall:  dates[dates.length - 1] ?? "",
      totalDays: dates.length,
      totalLocs: locs.size,
    });
  }

  // Sort by Total Days descending
  summaryRows.sort((a, b) => b.totalDays - a.totalDays);

  const rows: SheetData = [SUMMARY_HEADERS];
  for (const s of summaryRows) {
    const total    = s.ic + s.isms + s.og + s.osms;
    const totalMin = s.icMin + s.ogMin;
    rows.push([
      s.aParty, s.bParty,
      s.ic, s.isms, s.og, s.osms, total,
      s.icMin, s.ogMin, totalMin,
      s.firstCall, s.lastCall, s.totalDays, s.totalLocs,
    ]);
  }

  return rows;
}

// ── IMEI Summary sheet ────────────────────────────────────────────────────────

const IMEI_SUMMARY_HEADERS = [
  "IMEI", "OG", "ISMS", "IC", "OSMS", "Total", "Total Duration",
  "First Use", "Last Use", "Days Used",
];

function buildImeiSummarySheet(records: NormalizedCDR[]): SheetData {
  const groups = new Map<string, NormalizedCDR[]>();
  for (const rec of records) {
    const key = formatImei(rec.imei).toString();
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(rec);
  }

  const summaryRows: {
    imei: string;
    og: number; isms: number; ic: number; osms: number;
    totalDuration: number;
    firstUse: string; lastUse: string; daysUsed: number;
  }[] = [];

  for (const [imei, recs] of groups) {
    const og   = recs.filter(r => r.callType === "outgoing").length;
    const isms = recs.filter(r => r.callType === "incoming_sms").length;
    const ic   = recs.filter(r => r.callType === "incoming").length;
    const osms = recs.filter(r => r.callType === "outgoing_sms").length;

    const totalDuration = recs.reduce((s, r) => s + (r.duration ?? 0), 0);
    const dates = [...new Set(recs.map(r => r.datetime.split("T")[0]).filter(Boolean))].sort();

    summaryRows.push({
      imei,
      og, isms, ic, osms,
      totalDuration,
      firstUse: dates[0] ?? "",
      lastUse:  dates[dates.length - 1] ?? "",
      daysUsed: dates.length,
    });
  }

  summaryRows.sort((a, b) => b.daysUsed - a.daysUsed);

  const rows: SheetData = [IMEI_SUMMARY_HEADERS];
  for (const s of summaryRows) {
    rows.push([
      s.imei,
      s.og, s.isms, s.ic, s.osms,
      s.og + s.isms + s.ic + s.osms,
      s.totalDuration,
      s.firstUse, s.lastUse, s.daysUsed,
    ]);
  }

  return rows;
}

// ── Location Summary sheet ────────────────────────────────────────────────────

const LOCATION_SUMMARY_HEADERS = [
  "Location", "IC", "ISMS", "OG", "OSMS", "Total",
  "First Call", "Last Call", "T_Locations", "T_Days",
];

function buildLocationSummarySheet(records: NormalizedCDR[]): SheetData {
  const groups = new Map<string, NormalizedCDR[]>();
  for (const rec of records) {
    const key = rec.loc.trim() || "?";
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(rec);
  }

  const summaryRows: {
    loc: string;
    ic: number; isms: number; og: number; osms: number;
    firstCall: string; lastCall: string;
    total: number; tDays: number;
  }[] = [];

  for (const [loc, recs] of groups) {
    const ic   = recs.filter(r => r.callType === "incoming").length;
    const isms = recs.filter(r => r.callType === "incoming_sms").length;
    const og   = recs.filter(r => r.callType === "outgoing").length;
    const osms = recs.filter(r => r.callType === "outgoing_sms").length;
    const total = ic + isms + og + osms;

    const dates = [...new Set(recs.map(r => r.datetime.split("T")[0]).filter(Boolean))].sort();

    summaryRows.push({
      loc, ic, isms, og, osms, total,
      firstCall: dates[0] ?? "",
      lastCall:  dates[dates.length - 1] ?? "",
      tDays:     dates.length,
    });
  }

  // Sort by Total descending
  summaryRows.sort((a, b) => b.total - a.total);

  const rows: SheetData = [LOCATION_SUMMARY_HEADERS];
  for (const s of summaryRows) {
    rows.push([
      s.loc, s.ic, s.isms, s.og, s.osms, s.total,
      s.firstCall, s.lastCall,
      s.total,  // T_Locations = Total
      s.tDays,
    ]);
  }

  return rows;
}

// ── Addresses sheet ───────────────────────────────────────────────────────────

const ADDRESSES_HEADERS = [
  "B (Subscriber)", "Total Calls", "Duration (mins)",
  "First Call", "Last Call", "Days Called",
  "Subscriber Name", "Subscriber CNIC", "Subscriber Address",
];

function buildAddressesSheet(records: NormalizedCDR[]): SheetData {
  // Reuse the same per-B-party aggregation as the Summary sheet
  const groups = new Map<string, NormalizedCDR[]>();
  for (const rec of records) {
    const key = rec.bParty;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key)!.push(rec);
  }

  const summaryRows: {
    bParty: string | number;
    total: number;
    durationMins: number;
    firstCall: string;
    lastCall: string;
    daysCalled: number;
  }[] = [];

  for (const [bParty, recs] of groups) {
    const total = recs.length;
    const durationMins = Math.round(
      recs.reduce((s, r) => s + (r.duration ?? 0), 0) / 60
    );
    const dates = [...new Set(recs.map(r => r.datetime.split("T")[0]).filter(Boolean))].sort();
    const bNum = Number(bParty);

    summaryRows.push({
      bParty:       isNaN(bNum) ? bParty : bNum,
      total,
      durationMins,
      firstCall:    dates[0] ?? "",
      lastCall:     dates[dates.length - 1] ?? "",
      daysCalled:   dates.length,
    });
  }

  // Same sort as Summary: Days Called descending
  summaryRows.sort((a, b) => b.daysCalled - a.daysCalled);

  const rows: SheetData = [ADDRESSES_HEADERS];
  for (const s of summaryRows) {
    rows.push([
      s.bParty, s.total, s.durationMins,
      s.firstCall, s.lastCall, s.daysCalled,
      "Not Found", "N/A", "Not Available",
    ]);
  }

  return rows;
}

// ── Entry point ───────────────────────────────────────────────────────────────

/**
 * Build the output workbook sheets from normalized CDR records.
 * Sheets added so far: CDR Data, Summary.
 * Remaining: IMEI Summary, Location Summary, Addresses.
 */
export function buildOutputSheets(
  records: NormalizedCDR[]
): Record<string, SheetData> {
  return {
    "CDR Data":          buildCdrDataSheet(records),
    "Summary":           buildSummarySheet(records),
    "IMEI Summary":      buildImeiSummarySheet(records),
    "Location Summary":  buildLocationSummarySheet(records),
    "Addresses":         buildAddressesSheet(records),
  };
}
