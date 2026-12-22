/**
 * Primitive cell coercers for numeric, boolean, and text spreadsheet values.
 *
 * Spreadsheet exports routinely wrap numbers in currency symbols, thousands
 * separators, or accounting parentheses — e.g. `($1,250.50)`. These helpers
 * normalize raw strings deterministically without accepting JavaScript's
 * permissive `Number("") === 0` or `Number("Infinity")` pitfalls.
 */

export interface NumberCoerceOptions {
  /** Strip leading/trailing currency symbols or ISO codes (e.g. $, €, £, ৳, USD). */
  stripCurrency?: boolean;
  /** Allow thousands commas (e.g. `1,250,000.50`). */
  allowCommas?: boolean;
  /** Interpret accounting parentheses `(500.00)` as `-500`. */
  allowAccountingNegatives?: boolean;
}

export interface BooleanCoerceOptions {
  truthyValues?: readonly string[];
  falsyValues?: readonly string[];
}

const DEFAULT_TRUTHY: readonly string[] = ['true', '1', 'yes', 'y'];
const DEFAULT_FALSY: readonly string[] = ['false', '0', 'no', 'n'];

// Common currency symbols and 3-letter ISO currency codes at string boundaries.
const CURRENCY_PREFIX_RE = /^(?:[A-Z]{3}\s+|[$€£¥₹৳₩₺₽]\s*)/i;
const CURRENCY_SUFFIX_RE = /(?:\s+[A-Z]{3}|\s*[$€£¥₹৳₩₺₽])$/i;
const ACCOUNTING_NEGATIVE_RE = /^\((.+)\)$/;

/**
 * Parses a raw cell string into a finite JavaScript number, or returns `null`
 * if the value is empty or malformed.
 */
export function parseNumberValue(
  raw: string,
  options: NumberCoerceOptions = {},
): number | null {
  let text = raw.trim();
  if (text.length === 0) {
    return null;
  }

  let isNegative = false;
  if (options.allowAccountingNegatives) {
    const match = ACCOUNTING_NEGATIVE_RE.exec(text);
    if (match?.[1] !== undefined) {
      isNegative = true;
      text = match[1].trim();
    }
  }

  if (options.stripCurrency) {
    text = text.replace(CURRENCY_PREFIX_RE, '').replace(CURRENCY_SUFFIX_RE, '').trim();
  }

  if (options.allowCommas) {
    // Reject malformed comma runs like "1,,000" or leading/trailing commas.
    if (text.startsWith(',') || text.endsWith(',') || text.includes(',,')) {
      return null;
    }
    text = text.replace(/,/g, '');
  }

  if (text.length === 0) {
    return null;
  }

  // Reject whitespace-padded signs like "- 5" or non-standard hex/octal literals ("0x10").
  if (/^0[xbo]/i.test(text)) {
    return null;
  }

  const parsed = Number(text);
  if (!Number.isFinite(parsed)) {
    return null;
  }

  return isNegative ? -Math.abs(parsed) : parsed;
}

/**
 * Parses a raw cell string into a boolean using case-insensitive token lists.
 */
export function parseBooleanValue(
  raw: string,
  options: BooleanCoerceOptions = {},
): boolean | null {
  const normalized = raw.trim().toLowerCase();
  if (normalized.length === 0) {
    return null;
  }

  const truthy = options.truthyValues ?? DEFAULT_TRUTHY;
  const falsy = options.falsyValues ?? DEFAULT_FALSY;

  for (const token of truthy) {
    if (normalized === token.toLowerCase()) {
      return true;
    }
  }

  for (const token of falsy) {
    if (normalized === token.toLowerCase()) {
      return false;
    }
  }

  return null;
}

/**
 * Normalizes a raw string cell value according to column options.
 */
export function normalizeStringValue(raw: string, trim = false): string {
  return trim ? raw.trim() : raw;
}
