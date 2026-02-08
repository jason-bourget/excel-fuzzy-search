/**
 * Fuzzy and phonetic search for Excel cell values.
 * Handles typos (e.g. "Oprating Icom" → "Operating Income") and phonetic names (Soundex).
 */
import * as fuzz from "fuzzball";
import { soundex } from "soundex-code";

export interface SearchMatch {
  /** Display text of the cell */
  text: string;
  /** Sheet name */
  sheetName: string;
  /** Cell address (e.g. "B5") */
  address: string;
  /** Match score 0–100 (higher = better) */
  score: number;
  /** Row index (1-based) */
  row: number;
  /** Column index (1-based) */
  column: number;
}

/** Minimum score to include in results (0–100). */
const MIN_SCORE = 40;

/** Max number of results to return. */
const MAX_RESULTS = 50;

/**
 * Score a single choice against the query using fuzzy + optional phonetic boost.
 */
function scoreMatch(query: string, choice: string, usePhonetic: boolean): number {
  const q = (query || "").trim();
  const c = (choice || "").trim();
  if (!c) return 0;

  // Primary: token_set_ratio handles word order and partial matches (e.g. "Oprating Icom" vs "Operating Income")
  const fuzzyScore = fuzz.token_set_ratio(q, c);

  if (!usePhonetic || q.length < 2) return fuzzyScore;

  // Phonetic boost: if query sounds like choice (e.g. names), add up to 15 points
  const qSoundex = soundex(q);
  const cSoundex = soundex(c);
  const phoneticBoost = qSoundex && cSoundex && qSoundex === cSoundex ? 15 : 0;

  return Math.min(100, fuzzyScore + phoneticBoost);
}

/**
 * Run fuzzy search over a list of (text, sheetName, address, row, column) entries.
 */
export function search(
  query: string,
  choices: Array<{ text: string; sheetName: string; address: string; row: number; column: number }>,
  options?: { usePhonetic?: boolean; limit?: number }
): SearchMatch[] {
  const q = (query || "").trim();
  if (!q) return [];

  const usePhonetic = options?.usePhonetic !== false;
  const limit = options?.limit ?? MAX_RESULTS;

  const scored: SearchMatch[] = [];

  for (const c of choices) {
    const text = String(c.text ?? "").trim();
    if (!text) continue;

    const score = scoreMatch(q, text, usePhonetic);
    if (score >= MIN_SCORE) {
      scored.push({
        text,
        sheetName: c.sheetName,
        address: c.address,
        score,
        row: c.row,
        column: c.column,
      });
    }
  }

  scored.sort((a, b) => b.score - a.score);
  return scored.slice(0, limit);
}
