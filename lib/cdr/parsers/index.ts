import type { SheetData } from "@/lib/excel";
import type { NormalizedCDR, OperatorId, OperatorDefinition } from "../types";

import { OPERATOR1_HEADERS, parseOperator1 } from "./operator1";
import { OPERATOR2_HEADERS, parseOperator2 } from "./operator2";
import { OPERATOR3_HEADERS, parseOperator3 } from "./operator3";
import { OPERATOR4_HEADERS, parseOperator4 } from "./operator4";

// Central registry — order determines tie-breaking (first highest-scoring match wins)
export const OPERATOR_REGISTRY: OperatorDefinition[] = [
  {
    id:           "operator1",
    label:        "Mobilink Jazz",
    headerTokens: OPERATOR1_HEADERS,
    parse:        parseOperator1,
  },
  {
    id:           "operator2",
    label:        "Telenor",
    headerTokens: OPERATOR2_HEADERS,
    parse:        parseOperator2,
  },
  {
    id:           "operator3",
    label:        "Zong",
    headerTokens: OPERATOR3_HEADERS,
    parse:        parseOperator3,
  },
  {
    id:           "operator4",
    label:        "Ufone",
    headerTokens: OPERATOR4_HEADERS,
    parse:        parseOperator4,
  },
];

/**
 * Inspect the header row of a sheet and return the best-matching operator ID.
 * Returns null if no operator scores at or above the 50% threshold.
 */
/**
 * Inspect up to the first 10 rows and return the best-matching operator ID.
 * Scanning multiple rows handles formats like Zong that have subscriber metadata
 * rows before the real column header row.
 * Returns null if no operator scores at or above the 50% threshold.
 */
export function detectOperator(sheet: SheetData): OperatorId | null {
  if (!sheet || sheet.length === 0) return null;

  let bestId: OperatorId | null = null;
  let bestScore = 0;

  const scanLimit = Math.min(10, sheet.length);

  for (let rowIdx = 0; rowIdx < scanLimit; rowIdx++) {
    const headerRow = (sheet[rowIdx] ?? []).map((c) =>
      String(c ?? "").toLowerCase().trim()
    );

    for (const op of OPERATOR_REGISTRY) {
      if (op.headerTokens.length === 0) continue; // stub — never auto-select

      const matches = op.headerTokens.filter((token) =>
        headerRow.includes(token)
      ).length;

      const score = matches / op.headerTokens.length;

      if (score > bestScore && score >= 0.5) {
        bestScore = score;
        bestId = op.id;
      }
    }
  }

  return bestId;
}

/**
 * Parse a CDR sheet using the specified operator's parser.
 */
export function parseCDR(
  sheet: SheetData,
  operatorId: OperatorId
): NormalizedCDR[] {
  const op = OPERATOR_REGISTRY.find((o) => o.id === operatorId);
  if (!op) throw new Error(`Unknown operator: ${operatorId}`);
  return op.parse(sheet);
}
