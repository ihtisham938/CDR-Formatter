import type { SheetData } from "@/lib/excel";

export interface NormalizedCDR {
  callType:     string;        // "incoming" | "incoming_sms" | "outgoing" | "outgoing_sms"
  aParty:       string;        // Subject phone number (raw, trimmed)
  bParty:       string;        // Other party
  datetime:     string;        // ISO-8601 "YYYY-MM-DDTHH:MM:SS"
  duration:     number | null; // Seconds for calls, null for SMS
  imsi:         string;
  imei:         string;        // Full raw IMEI string (15 digits)
  lac:          number | null; // Location Area Code (decoded from cellId)
  cid:          number | null; // Cell Identity (decoded from cellId)
  loc:          string;        // Site location text (before "|" in SiteLocation)
  lat:          number | null; // Latitude, truncated to 4 decimal places
  lng:          number | null; // Longitude, truncated to 4 decimal places
}

export type OperatorId = "operator1" | "operator2" | "operator3" | "operator4";

export interface OperatorDefinition {
  id:           OperatorId;
  label:        string;
  headerTokens: string[];     // lowercase-trimmed header fingerprint for auto-detect
  parse:        (sheet: SheetData) => NormalizedCDR[];
}
