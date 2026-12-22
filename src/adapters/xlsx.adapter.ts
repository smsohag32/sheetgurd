/**
 * SheetJS (`xlsx`) WorkbookAdapter for reading `.xlsx`, `.xls`, and `.ods` files.
 *
 * Uses a lazy dynamic import so applications that only validate CSVs never load
 * or bundle SheetJS. Raw numeric values are preserved as strings so Excel serial
 * dates are coerced deterministically in UTC by SheetGuard's date parser rather
 * than SheetJS's local-timezone Date conversion.
 */

import { formatIsoDate } from '../core/coercer/date.js';
import type {
  ParsedSheet,
  ParseSheetOptions,
  WorkbookAdapter,
  WorkbookInput,
} from '../core/types.js';

type SheetJsModule = typeof import('xlsx');

async function loadSheetJs(): Promise<SheetJsModule> {
  try {
    return await import('xlsx');
  } catch {
    throw new Error(
      'sheetguard: Optional peer dependency "xlsx" is required to parse Excel files. Install it with `pnpm add xlsx` or `npm install xlsx`.',
    );
  }
}

async function toUint8Array(input: WorkbookInput): Promise<Uint8Array> {
  if (input instanceof Uint8Array) {
    return input;
  }
  if (input instanceof ArrayBuffer) {
    return new Uint8Array(input);
  }
  if (typeof input === 'string') {
    return new TextEncoder().encode(input);
  }
  const buffer = await input.arrayBuffer();
  return new Uint8Array(buffer);
}

function cellToString(value: unknown): string {
  if (value === null || value === undefined) {
    return '';
  }
  if (typeof value === 'string') {
    return value;
  }
  if (typeof value === 'number') {
    return Number.isFinite(value) ? String(value) : '';
  }
  if (typeof value === 'boolean') {
    return value ? 'true' : 'false';
  }
  if (value instanceof Date) {
    return formatIsoDate(value);
  }
  return String(value);
}

function isRowBlank(row: readonly string[]): boolean {
  for (let i = 0; i < row.length; i++) {
    if ((row[i] ?? '').trim().length > 0) {
      return false;
    }
  }
  return true;
}

/**
 * Built-in WorkbookAdapter backed by SheetJS (`xlsx`).
 */
export const xlsxAdapter: WorkbookAdapter = {
  name: 'xlsx',
  extensions: ['.xlsx', '.xls', '.xlsm', '.xlsb', '.ods'],
  async parse(input: WorkbookInput, options: ParseSheetOptions = {}): Promise<ParsedSheet> {
    const XLSX = await loadSheetJs();
    const bytes = await toUint8Array(input);

    const workbook = XLSX.read(bytes, {
      type: 'array',
      // Keep raw serial numbers so our UTC date coercer avoids timezone drift.
      cellDates: false,
      dense: false,
    });

    const targetName =
      options.sheetName && workbook.SheetNames.includes(options.sheetName)
        ? options.sheetName
        : workbook.SheetNames[options.sheetIndex ?? 0];

    if (!targetName) {
      return { sheetName: options.sheetName ?? 'Sheet1', headers: [], rows: [] };
    }

    const worksheet = workbook.Sheets[targetName];
    if (!worksheet) {
      return { sheetName: targetName, headers: [], rows: [] };
    }

    const rawMatrix = XLSX.utils.sheet_to_json<unknown[]>(worksheet, {
      header: 1,
      raw: true,
      defval: '',
      blankrows: false,
    });

    if (rawMatrix.length === 0) {
      return { sheetName: targetName, headers: [], rows: [] };
    }

    const headerRow = (rawMatrix[0] ?? []).map(cellToString);
    const colCount = headerRow.length;
    const rows: string[][] = [];

    for (let r = 1; r < rawMatrix.length; r++) {
      const sourceRow = rawMatrix[r] ?? [];
      const rowWidth = Math.max(colCount, sourceRow.length);
      const normalizedRow = new Array<string>(rowWidth);
      for (let c = 0; c < rowWidth; c++) {
        normalizedRow[c] = cellToString(sourceRow[c]);
      }

      if (!isRowBlank(normalizedRow)) {
        rows.push(normalizedRow);
      }
    }

    return {
      sheetName: targetName,
      headers: headerRow,
      rows,
    };
  },
};
