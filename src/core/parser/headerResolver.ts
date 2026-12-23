/**
 * Header normalization, alias matching, and Levenshtein fuzzy suggestion engine.
 *
 * Real-world spreadsheet uploads rarely use exact camelCase keys: users rename
 * columns ("Account_No.", "Account Number *"), reorder them, or introduce typos
 * ("AcountNumber"). This module maps raw file headers to canonical schema keys
 * deterministically and surfaces actionable diagnostics for UI column-mappers.
 */

import type { ColumnRecord, SheetSchema } from '../schema/defineSheetSchema.js';
import type {
  HeaderDiagnostics,
  HeaderMatchSource,
  HeaderSuggestion,
  ResolvedHeader,
  UnmappedHeader,
} from '../types.js';

export interface ResolveHeadersOptions {
  /**
   * Explicit overrides mapping a 0-based file column index to a schema column key.
   * Manual mappings take precedence over automatic matching.
   */
  manualMapping?: Readonly<Record<number, string>>;
  /**
   * Maximum relative edit distance ratio (0..1) allowed for fuzzy suggestions.
   * Defaults to 0.35 (with a minimum floor of 2 edits for short column names).
   */
  fuzzyThresholdRatio?: number;
  /** 0-based worksheet row index where `rawHeaders` originated (default: 0). */
  headerRowIndex?: number;
}

const BOM_RE = /^\uFEFF/;
const NON_ALNUM_RE = /[^a-z0-9]+/g;

/**
 * Strips BOM, required-marker asterisks, case, and punctuation so variants like
 * `"Account_No."`, `"account no"`, and `"ACCOUNT-NO*"` normalize to `"accountno"`.
 */
export function normalizeHeaderToken(header: string): string {
  return header.replace(BOM_RE, '').trim().toLowerCase().replace(NON_ALNUM_RE, '');
}

/**
 * Computes the Levenshtein edit distance between two strings using O(min(a, b))
 * memory via a rolling two-row DP buffer.
 */
export function levenshteinDistance(a: string, b: string): number {
  if (a === b) return 0;
  if (a.length === 0) return b.length;
  if (b.length === 0) return a.length;

  // Keep `short` as the column dimension to minimize row allocation.
  const short = a.length <= b.length ? a : b;
  const long = a.length <= b.length ? b : a;

  let prev = new Array<number>(short.length + 1);
  let curr = new Array<number>(short.length + 1);

  for (let j = 0; j <= short.length; j++) {
    prev[j] = j;
  }

  for (let i = 1; i <= long.length; i++) {
    curr[0] = i;
    const longChar = long.charCodeAt(i - 1);

    for (let j = 1; j <= short.length; j++) {
      const cost = longChar === short.charCodeAt(j - 1) ? 0 : 1;
      const deletion = (prev[j] ?? 0) + 1;
      const insertion = (curr[j - 1] ?? 0) + 1;
      const substitution = (prev[j - 1] ?? 0) + cost;
      curr[j] = Math.min(deletion, insertion, substitution);
    }

    const tmp = prev;
    prev = curr;
    curr = tmp;
  }

  return prev[short.length] ?? 0;
}

interface LookupEntry {
  columnKey: string;
  source: Exclude<HeaderMatchSource, 'manual'>;
}

interface FuzzyCandidate {
  columnKey: string;
  label: string;
  tokens: string[];
}

/**
 * Resolves raw spreadsheet headers against a SheetSchema and produces a complete
 * diagnostic report (resolved headers, missing required columns, and fuzzy
 * suggestions for any unrecognized headers).
 */
export function resolveHeaders<TColumns extends ColumnRecord>(
  rawHeaders: readonly string[],
  schema: SheetSchema<TColumns>,
  options: ResolveHeadersOptions = {},
): HeaderDiagnostics {
  const fuzzyRatio = options.fuzzyThresholdRatio ?? 0.35;
  const manualMapping = options.manualMapping ?? {};

  // Build normalized lookup table respecting precedence: key > label > alias.
  const exactLookup = new Map<string, LookupEntry>();
  const fuzzyCandidates: FuzzyCandidate[] = [];

  for (const columnKey of schema.columnKeys) {
    const colDef = schema.columns[columnKey];
    if (!colDef) continue;

    const label = colDef.config.label ?? columnKey;
    const tokens: string[] = [];

    const registerToken = (raw: string, source: Exclude<HeaderMatchSource, 'manual'>) => {
      const token = normalizeHeaderToken(raw);
      if (token.length === 0) return;
      tokens.push(token);
      if (!exactLookup.has(token)) {
        exactLookup.set(token, { columnKey, source });
      }
    };

    registerToken(columnKey, 'exact_key');
    if (colDef.config.label) {
      registerToken(colDef.config.label, 'exact_label');
    }
    for (const alias of colDef.config.aliases) {
      registerToken(alias, 'alias');
    }

    fuzzyCandidates.push({ columnKey, label, tokens });
  }

  const columnKeyToIndex = new Map<string, number>();
  const indexToColumnKey = new Map<number, string>();
  const resolved: ResolvedHeader[] = [];
  const pendingUnmapped: Array<{ rawHeader: string; colIndex: number; normalized: string }> = [];

  // Pass 1: Apply explicit manual mappings first so they reserve their target keys.
  for (let colIndex = 0; colIndex < rawHeaders.length; colIndex++) {
    const manualKey = manualMapping[colIndex];
    if (manualKey && manualKey in schema.columns && !columnKeyToIndex.has(manualKey)) {
      const rawHeader = rawHeaders[colIndex] ?? '';
      columnKeyToIndex.set(manualKey, colIndex);
      indexToColumnKey.set(colIndex, manualKey);
      resolved.push({ rawHeader, colIndex, columnKey: manualKey, source: 'manual' });
    }
  }

  // Pass 2: Match remaining headers via normalized exact key, label, or alias.
  for (let colIndex = 0; colIndex < rawHeaders.length; colIndex++) {
    if (indexToColumnKey.has(colIndex)) continue;

    const rawHeader = rawHeaders[colIndex] ?? '';
    const normalized = normalizeHeaderToken(rawHeader);
    const hit = normalized.length > 0 ? exactLookup.get(normalized) : undefined;

    if (hit && !columnKeyToIndex.has(hit.columnKey)) {
      columnKeyToIndex.set(hit.columnKey, colIndex);
      indexToColumnKey.set(colIndex, hit.columnKey);
      resolved.push({
        rawHeader,
        colIndex,
        columnKey: hit.columnKey,
        source: hit.source,
      });
    } else {
      pendingUnmapped.push({ rawHeader, colIndex, normalized });
    }
  }

  // Pass 3: Suggest closest unmatched schema column for each unmapped header.
  const unmapped: UnmappedHeader[] = pendingUnmapped.map(({ rawHeader, colIndex, normalized }) => {
    if (normalized.length === 0) {
      return { rawHeader, colIndex };
    }

    let best: HeaderSuggestion | undefined;

    for (const candidate of fuzzyCandidates) {
      if (columnKeyToIndex.has(candidate.columnKey)) {
        continue;
      }

      for (const token of candidate.tokens) {
        const distance = levenshteinDistance(normalized, token);
        const maxAllowed = Math.max(2, Math.floor(Math.max(normalized.length, token.length) * fuzzyRatio));

        if (distance <= maxAllowed && (!best || distance < best.distance)) {
          best = {
            columnKey: candidate.columnKey,
            label: candidate.label,
            distance,
          };
        }
      }
    }

    return best ? { rawHeader, colIndex, suggestion: best } : { rawHeader, colIndex };
  });

  // Sort resolved headers by file column order for deterministic UI presentation.
  resolved.sort((a, b) => a.colIndex - b.colIndex);

  const missingRequired: string[] = [];
  for (const columnKey of schema.columnKeys) {
    const colDef = schema.columns[columnKey];
    if (colDef?.config.required && !columnKeyToIndex.has(columnKey)) {
      missingRequired.push(columnKey);
    }
  }

  return {
    headerRowIndex: options.headerRowIndex ?? 0,
    rawHeaders: [...rawHeaders],
    resolved,
    missingRequired,
    unmapped,
    columnKeyToIndex,
    indexToColumnKey,
  };
}

/**
 * Scans the leading rows of a spreadsheet to locate the real table header row
 * when an uploaded workbook contains title banners, logos, or blank top rows.
 *
 * Returns `0` when the first row already matches the schema cleanly, or the
 * 0-based index of the highest-scoring header row within `maxScanRows`.
 */
export function detectHeaderRowIndex<TColumns extends ColumnRecord>(
  leadingRows: readonly (readonly string[])[],
  schema: SheetSchema<TColumns>,
  maxScanRows = 15,
): number {
  const limit = Math.min(leadingRows.length, Math.max(1, maxScanRows));
  if (limit <= 1) return 0;

  let bestIndex = 0;
  let bestScore = -1;

  for (let r = 0; r < limit; r++) {
    const candidate = leadingRows[r];
    if (!candidate || candidate.length === 0) continue;

    const diag = resolveHeaders(candidate, schema);
    const matched = diag.resolved.length;
    if (matched === 0) continue;

    // Weight required column matches higher so a title banner containing a single
    // coincidental word never beats the actual column header row below it.
    let requiredMatched = 0;
    for (const item of diag.resolved) {
      if (schema.columns[item.columnKey]?.config.required) {
        requiredMatched++;
      }
    }

    const score = matched * 10 + requiredMatched * 15;
    if (score > bestScore) {
      bestScore = score;
      bestIndex = r;
    }
  }

  return bestIndex;
}
