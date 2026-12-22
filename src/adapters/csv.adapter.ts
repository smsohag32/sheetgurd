/**
 * Zero-dependency RFC-4180 CSV parser, UTF-8 BOM serializer, and WorkbookAdapter.
 *
 * Designed as a single-pass character state machine rather than `split('\n')`
 * so quoted fields containing embedded newlines, delimiters, or escaped double
 * quotes (`""`) parse accurately without extra library overhead.
 */

import type { ParsedSheet, WorkbookAdapter, WorkbookInput } from '../core/types.js';

export interface CsvParseOptions {
  /** Field delimiter character (defaults to `,`). */
  delimiter?: string;
  /** Drop completely blank rows (defaults to `true`). */
  skipEmptyRows?: boolean;
  /** Sheet name reported in the resulting `ParsedSheet`. */
  sheetName?: string;
}

export interface CsvSerializeOptions {
  /** Field delimiter character (defaults to `,`). */
  delimiter?: string;
  /**
   * Prepends UTF-8 BOM (`\uFEFF`) so Microsoft Excel on Windows opens
   * non-ASCII scripts (Bangla, Arabic, accented Latin) without mojibake.
   * Defaults to `true`.
   */
  includeBom?: boolean;
  /** Line terminator (defaults to `\r\n` per RFC-4180). */
  lineEnding?: '\r\n' | '\n';
}

function isRowBlank(row: readonly string[]): boolean {
  for (let i = 0; i < row.length; i++) {
    const cell = row[i];
    if (cell !== undefined && cell.trim().length > 0) {
      return false;
    }
  }
  return true;
}

/**
 * Parses a raw CSV string into a compact `ParsedSheet` (`headers` + `string[][]`).
 */
export function parseCsvText(input: string, options: CsvParseOptions = {}): ParsedSheet {
  const delimiter = options.delimiter ?? ',';
  const skipEmptyRows = options.skipEmptyRows ?? true;
  const sheetName = options.sheetName ?? 'CSV';

  // Strip UTF-8 BOM if present at byte 0 so the first header matches cleanly.
  const text = input.charCodeAt(0) === 0xfeff ? input.slice(1) : input;
  if (text.length === 0) {
    return { sheetName, headers: [], rows: [] };
  }

  const matrix: string[][] = [];
  let currentRow: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!;

    if (inQuotes) {
      if (ch === '"') {
        // Escaped double quote ("") inside a quoted field.
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
    } else if (ch === delimiter) {
      currentRow.push(field);
      field = '';
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && text[i + 1] === '\n') {
        i++;
      }
      currentRow.push(field);
      field = '';
      if (!skipEmptyRows || !isRowBlank(currentRow)) {
        matrix.push(currentRow);
      }
      currentRow = [];
    } else {
      field += ch;
    }
  }

  // Flush final field/row if the file did not end with a trailing newline.
  if (field.length > 0 || currentRow.length > 0) {
    currentRow.push(field);
    if (!skipEmptyRows || !isRowBlank(currentRow)) {
      matrix.push(currentRow);
    }
  }

  if (matrix.length === 0) {
    return { sheetName, headers: [], rows: [] };
  }

  const headers = matrix[0] ?? [];
  const rows = matrix.slice(1);

  return { sheetName, headers, rows };
}

function escapeCsvCell(value: string, delimiter: string): string {
  const needsQuotes =
    value.includes(delimiter) ||
    value.includes('"') ||
    value.includes('\n') ||
    value.includes('\r');

  if (!needsQuotes) {
    return value;
  }

  return `"${value.replace(/"/g, '""')}"`;
}

/**
 * Serializes headers and matrix rows into an RFC-4180 compliant CSV string.
 */
export function serializeCsv(
  headers: readonly string[],
  rows: readonly (readonly string[])[],
  options: CsvSerializeOptions = {},
): string {
  const delimiter = options.delimiter ?? ',';
  const includeBom = options.includeBom ?? true;
  const lineEnding = options.lineEnding ?? '\r\n';

  const lines: string[] = [headers.map((h) => escapeCsvCell(h, delimiter)).join(delimiter)];

  for (let r = 0; r < rows.length; r++) {
    const row = rows[r] ?? [];
    const cells = new Array<string>(headers.length);
    for (let c = 0; c < headers.length; c++) {
      cells[c] = escapeCsvCell(row[c] ?? '', delimiter);
    }
    lines.push(cells.join(delimiter));
  }

  const body = lines.join(lineEnding);
  return includeBom ? `\uFEFF${body}` : body;
}

async function readInputAsText(input: WorkbookInput): Promise<string> {
  if (typeof input === 'string') {
    return input;
  }
  if (input instanceof Uint8Array) {
    return new TextDecoder('utf-8').decode(input);
  }
  if (input instanceof ArrayBuffer) {
    return new TextDecoder('utf-8').decode(new Uint8Array(input));
  }
  // File and Blob both expose `.text()` in Node 18+ and modern browsers.
  return input.text();
}

/**
 * Built-in WorkbookAdapter for `.csv` inputs.
 */
export const csvAdapter: WorkbookAdapter = {
  name: 'csv',
  extensions: ['.csv'],
  async parse(input, options) {
    const text = await readInputAsText(input);
    return parseCsvText(text, { sheetName: options?.sheetName ?? 'CSV' });
  },
};
