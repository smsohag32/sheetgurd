/**
 * Strict UTC date coercion covering ISO strings, locale-explicit slash/dash
 * formats, and Excel numeric serial dates.
 *
 * All parsed dates are normalized to midnight UTC so server or browser local
 * timezones never shift calendar dates backward or forward by a day.
 */

export type DateFormat =
  | 'YYYY-MM-DD'
  | 'DD/MM/YYYY'
  | 'MM/DD/YYYY'
  | 'DD-MM-YYYY'
  | 'MM-DD-YYYY'
  | 'EXCEL_SERIAL'
  | 'ISO';

export const DEFAULT_DATE_FORMATS: readonly DateFormat[] = [
  'YYYY-MM-DD',
  'EXCEL_SERIAL',
  'ISO',
];

const MS_PER_DAY = 86_400_000;
// Serial 2958465 corresponds to 9999-12-31 in Excel's 1900 date system.
const MAX_EXCEL_SERIAL = 2_958_465;

const YMD_RE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/;
const DMY_SLASH_RE = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/;
const DMY_DASH_RE = /^(\d{1,2})-(\d{1,2})-(\d{4})$/;
const ISO_DATETIME_RE =
  /^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/;
const NUMERIC_SERIAL_RE = /^\d+(?:\.\d+)?$/;

/**
 * Builds a UTC Date only if the calendar triplet is real (e.g. rejects Feb 30).
 */
function buildStrictUtcDate(year: number, month: number, day: number): Date | null {
  if (year < 1000 || year > 9999 || month < 1 || month > 12 || day < 1 || day > 31) {
    return null;
  }

  const timestamp = Date.UTC(year, month - 1, day);
  const date = new Date(timestamp);

  // Guard against JS Date rollover (e.g. 2026-02-30 silently becoming 2026-03-02).
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    return null;
  }

  return date;
}

/**
 * Converts an Excel 1900-system serial date number into a UTC Date.
 *
 * Excel intentionally preserves the Lotus 1-2-3 leap-year bug where serial 60
 * represents the nonexistent date 1900-02-29. Serials >= 60 therefore use
 * 1899-12-30 as day 0, while serials 1..59 use 1899-12-31.
 */
export function excelSerialToUtcDate(serial: number): Date | null {
  if (!Number.isFinite(serial) || serial < 1 || serial > MAX_EXCEL_SERIAL) {
    return null;
  }

  // Serial 60 is the fictional 1900-02-29 in Excel; reject it as an invalid date.
  const wholeDays = Math.floor(serial);
  if (wholeDays === 60) {
    return null;
  }

  const epochUtc = wholeDays > 60 ? Date.UTC(1899, 11, 30) : Date.UTC(1899, 11, 31);
  return new Date(epochUtc + wholeDays * MS_PER_DAY);
}

/**
 * Attempts to parse a raw spreadsheet cell string into a UTC Date using the
 * declared format precedence. Format order is respected strictly to avoid
 * silent DD/MM vs MM/DD ambiguity.
 */
export function parseDateValue(
  raw: string,
  formats: readonly DateFormat[] = DEFAULT_DATE_FORMATS,
): Date | null {
  const trimmed = raw.trim();
  if (trimmed.length === 0) {
    return null;
  }

  for (const format of formats) {
    switch (format) {
      case 'YYYY-MM-DD': {
        const match = YMD_RE.exec(trimmed);
        if (match) {
          const parsed = buildStrictUtcDate(
            Number(match[1]),
            Number(match[2]),
            Number(match[3]),
          );
          if (parsed) return parsed;
        }
        break;
      }

      case 'DD/MM/YYYY': {
        const match = DMY_SLASH_RE.exec(trimmed);
        if (match) {
          const parsed = buildStrictUtcDate(
            Number(match[3]),
            Number(match[2]),
            Number(match[1]),
          );
          if (parsed) return parsed;
        }
        break;
      }

      case 'MM/DD/YYYY': {
        const match = DMY_SLASH_RE.exec(trimmed);
        if (match) {
          const parsed = buildStrictUtcDate(
            Number(match[3]),
            Number(match[1]),
            Number(match[2]),
          );
          if (parsed) return parsed;
        }
        break;
      }

      case 'DD-MM-YYYY': {
        const match = DMY_DASH_RE.exec(trimmed);
        if (match) {
          const parsed = buildStrictUtcDate(
            Number(match[3]),
            Number(match[2]),
            Number(match[1]),
          );
          if (parsed) return parsed;
        }
        break;
      }

      case 'MM-DD-YYYY': {
        const match = DMY_DASH_RE.exec(trimmed);
        if (match) {
          const parsed = buildStrictUtcDate(
            Number(match[3]),
            Number(match[1]),
            Number(match[2]),
          );
          if (parsed) return parsed;
        }
        break;
      }

      case 'EXCEL_SERIAL': {
        if (NUMERIC_SERIAL_RE.test(trimmed)) {
          const serial = Number(trimmed);
          const parsed = excelSerialToUtcDate(serial);
          if (parsed) return parsed;
        }
        break;
      }

      case 'ISO': {
        const match = ISO_DATETIME_RE.exec(trimmed);
        if (match) {
          // Validate calendar triplet before trusting Date.parse.
          const calendarValid = buildStrictUtcDate(
            Number(match[1]),
            Number(match[2]),
            Number(match[3]),
          );
          if (!calendarValid) {
            break;
          }
          // When a time component is present, preserve the exact UTC instant.
          if (match[4] !== undefined) {
            const ms = Date.parse(trimmed);
            if (!Number.isNaN(ms)) {
              return new Date(ms);
            }
          }
          return calendarValid;
        }
        break;
      }
    }
  }

  return null;
}

/**
 * Formats a Date as a canonical `YYYY-MM-DD` UTC string for error messages and exports.
 */
export function formatIsoDate(date: Date): string {
  const year = String(date.getUTCFullYear()).padStart(4, '0');
  const month = String(date.getUTCMonth() + 1).padStart(2, '0');
  const day = String(date.getUTCDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}
