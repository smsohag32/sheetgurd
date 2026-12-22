/**
 * Clean canonical workbook exporter (`sheetguard/exporter`).
 *
 * Outputs normalized, schema-ordered data as either a styled `.xlsx` workbook
 * (with native numeric types and ISO dates) or a UTF-8 BOM `.csv` byte buffer.
 */

import { serializeCsv } from '../adapters/csv.adapter.js';
import {
  loadExcelJs,
  sanitizeSheetName,
  workbookToUint8Array,
} from '../adapters/exceljs.adapter.js';
import { formatIsoDate } from '../core/coercer/date.js';
import type { ColumnRecord } from '../core/schema/defineSheetSchema.js';
import type { ValidationResult } from '../core/validator/validateWorkbook.js';

export interface ExportCleanWorkbookOptions {
  /** Output file format (default: `'xlsx'`). */
  format?: 'xlsx' | 'csv';
  /** Exclude rows that still have validation errors (default: true). */
  onlyValid?: boolean;
  /**
   * Whether column headers use canonical schema keys (`accountNumber`) or
   * human-readable labels (`Account Number`). Defaults to `'key'`.
   */
  headerStyle?: 'key' | 'label';
  /** Prepend UTF-8 BOM when exporting CSV (default: true). */
  includeBom?: boolean;
  /** Override worksheet name for `.xlsx` output. */
  sheetName?: string;
}

function serializeValueForCsv(value: unknown): string {
  if (value === null || value === undefined) {
    return '';
  }
  if (value instanceof Date) {
    return formatIsoDate(value);
  }
  return String(value);
}

function serializeValueForExcel(value: unknown): string | number | boolean {
  if (value === null || value === undefined) {
    return '';
  }
  if (value instanceof Date) {
    return formatIsoDate(value);
  }
  if (typeof value === 'number' || typeof value === 'boolean' || typeof value === 'string') {
    return value;
  }
  return String(value);
}

/**
 * Exports normalized canonical rows from a `ValidationResult` into `.xlsx` or
 * `.csv` bytes (`Uint8Array`).
 */
export async function exportCleanWorkbook<TColumns extends ColumnRecord>(
  result: ValidationResult<TColumns>,
  options: ExportCleanWorkbookOptions = {},
): Promise<Uint8Array> {
  const format = options.format ?? 'xlsx';
  const onlyValid = options.onlyValid ?? true;
  const headerStyle = options.headerStyle ?? 'key';
  const columnKeys = result.schema.columnKeys;

  const headers = columnKeys.map((key) => {
    if (headerStyle === 'label') {
      return result.schema.columns[key]?.config.label ?? key;
    }
    return key;
  });

  const typedRows = result.toTypedRows({ onlyValid });

  if (format === 'csv') {
    const csvRows = typedRows.map((row) =>
      columnKeys.map((key) => serializeValueForCsv((row as Record<string, unknown>)[key])),
    );
    const csvText = serializeCsv(headers, csvRows, {
      includeBom: options.includeBom ?? true,
    });
    return new TextEncoder().encode(csvText);
  }

  const ExcelJS = await loadExcelJs();
  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'sheetguard';
  workbook.created = new Date();

  const sheetName = sanitizeSheetName(options.sheetName ?? result.sheetName, 'Clean_Data');
  const sheet = workbook.addWorksheet(sheetName, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const headerRow = sheet.getRow(1);
  headerRow.height = 22;
  headers.forEach((title, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = title;
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF0F172A' },
    };
  });
  headerRow.commit();

  for (let r = 0; r < typedRows.length; r++) {
    const rowObj = typedRows[r] as Record<string, unknown>;
    const excelRow = sheet.getRow(r + 2);
    for (let c = 0; c < columnKeys.length; c++) {
      excelRow.getCell(c + 1).value = serializeValueForExcel(rowObj[columnKeys[c]!]);
    }
    excelRow.commit();
  }

  headers.forEach((h, idx) => {
    sheet.getColumn(idx + 1).width = Math.min(36, Math.max(14, h.length + 4));
  });

  return workbookToUint8Array(workbook);
}
