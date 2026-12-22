/**
 * Schema-driven styled `.xlsx` template generator (`sheetguard/template`).
 *
 * Generates ready-to-fill Excel workbooks directly from a `SheetSchema` with
 * styled headers, required markers, sample rows, frozen panes, an optional
 * Data Dictionary (`Instructions`) sheet, and native Excel dropdown lists for
 * `enum` columns.
 */

import type * as ExcelJS from 'exceljs';
import {
  columnNumberToLetter,
  loadExcelJs,
  sanitizeSheetName,
  workbookToUint8Array,
} from '../adapters/exceljs.adapter.js';
import { formatIsoDate } from '../core/coercer/date.js';
import type { ColumnMeta } from '../core/schema/column.js';
import type { ColumnRecord, SheetSchema } from '../core/schema/defineSheetSchema.js';

export interface GenerateTemplateOptions {
  /** Number of pre-filled sample rows generated from `col.example(...)` (default: 1). */
  includeSampleRows?: number;
  /** Freeze the top header row for easier scrolling (default: true). */
  freezeHeader?: boolean;
  /** Append a second `Instructions` sheet documenting every column (default: true). */
  addInstructionsSheet?: boolean;
  /** Append ` *` to required column headers (default: true). */
  markRequiredHeaders?: boolean;
  /** Number of data rows to receive native Excel dropdown validations (default: 1000). */
  validationRowCount?: number;
  /** Header background ARGB hex color without `#` (default: `FF0F172A`). */
  headerFillArgb?: string;
  /** Header text ARGB hex color without `#` (default: `FFFFFFFF`). */
  headerFontArgb?: string;
}

const HIDDEN_LISTS_SHEET = '_SheetGuard_Lists';
// OOXML inline list validations corrupt workbooks when the formula exceeds 255 characters.
const MAX_INLINE_LIST_LENGTH = 250;

function formatConstraintsSummary(meta: ColumnMeta): string {
  const parts: string[] = [];

  if (meta.values && meta.values.length > 0) {
    parts.push(`Allowed: ${meta.values.join(', ')}`);
  }
  if (meta.formats && meta.formats.length > 0) {
    parts.push(`Formats: ${meta.formats.join(', ')}`);
  }
  if (meta.minLength !== undefined) {
    parts.push(`Min length: ${meta.minLength}`);
  }
  if (meta.maxLength !== undefined) {
    parts.push(`Max length: ${meta.maxLength}`);
  }
  if (meta.min !== undefined) {
    const formatted = meta.min instanceof Date ? formatIsoDate(meta.min) : String(meta.min);
    parts.push(`Min: ${formatted}`);
  }
  if (meta.max !== undefined) {
    const formatted = meta.max instanceof Date ? formatIsoDate(meta.max) : String(meta.max);
    parts.push(`Max: ${formatted}`);
  }

  return parts.join(' | ');
}

function estimateColumnWidth(headerText: string, meta: ColumnMeta): number {
  let longest = headerText.length;
  if (meta.example !== undefined) {
    longest = Math.max(longest, String(meta.example).length);
  }
  if (meta.values) {
    for (const val of meta.values) {
      longest = Math.max(longest, val.length);
    }
  }
  return Math.min(42, Math.max(14, longest + 4));
}

/**
 * Builds an Excel list validation formula for an enum column.
 *
 * Uses an inline quoted list when short and comma-free; otherwise writes the
 * allowed values into a hidden worksheet column and returns a range reference
 * to stay under Excel's 255-character inline validation limit.
 */
function buildEnumListFormula(
  workbook: ExcelJS.Workbook,
  values: readonly string[],
  listColCursor: { index: number },
): string {
  const hasReservedChars = values.some((v) => v.includes(',') || v.includes('"'));
  const inlineFormula = `"${values.join(',')}"`;

  if (!hasReservedChars && inlineFormula.length <= MAX_INLINE_LIST_LENGTH) {
    return inlineFormula;
  }

  let hiddenSheet = workbook.getWorksheet(HIDDEN_LISTS_SHEET);
  if (!hiddenSheet) {
    hiddenSheet = workbook.addWorksheet(HIDDEN_LISTS_SHEET, {
      state: 'veryHidden',
    });
  }

  const colIndex = listColCursor.index++;
  const colLetter = columnNumberToLetter(colIndex);
  for (let i = 0; i < values.length; i++) {
    hiddenSheet.getCell(i + 1, colIndex).value = values[i];
  }

  return `'${HIDDEN_LISTS_SHEET}'!$${colLetter}$1:$${colLetter}$${values.length}`;
}

/**
 * Generates a styled `.xlsx` template workbook as a `Uint8Array` directly from
 * a `SheetSchema`.
 */
export async function generateTemplate<TColumns extends ColumnRecord>(
  schema: SheetSchema<TColumns>,
  options: GenerateTemplateOptions = {},
): Promise<Uint8Array> {
  const ExcelJS = await loadExcelJs();
  const includeSampleRows = Math.max(0, options.includeSampleRows ?? 1);
  const freezeHeader = options.freezeHeader ?? true;
  const addInstructionsSheet = options.addInstructionsSheet ?? true;
  const markRequiredHeaders = options.markRequiredHeaders ?? true;
  const validationRowCount = Math.max(1, options.validationRowCount ?? 1000);
  const headerFillArgb = options.headerFillArgb ?? 'FF0F172A';
  const headerFontArgb = options.headerFontArgb ?? 'FFFFFFFF';

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'sheetguard';
  workbook.created = new Date();

  const sheetName = sanitizeSheetName(schema.sheetName, 'Template');
  const dataSheet = workbook.addWorksheet(sheetName, {
    views: freezeHeader ? [{ state: 'frozen', ySplit: 1 }] : undefined,
  });

  const headerRow = dataSheet.getRow(1);
  headerRow.height = 24;

  const listColCursor = { index: 1 };

  schema.columnKeys.forEach((colKey, idx) => {
    const colNumber = idx + 1;
    const colDef = schema.columns[colKey]!;
    const meta = colDef.config;
    const baseLabel = meta.label ?? colKey;
    const headerText = markRequiredHeaders && meta.required ? `${baseLabel} *` : baseLabel;

    const cell = headerRow.getCell(colNumber);
    cell.value = headerText;
    cell.font = { bold: true, color: { argb: headerFontArgb }, size: 11 };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: headerFillArgb },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };

    if (meta.description) {
      cell.note = meta.description;
    }

    dataSheet.getColumn(colNumber).width = estimateColumnWidth(headerText, meta);

    // Populate optional sample rows from schema examples.
    for (let s = 0; s < includeSampleRows; s++) {
      if (meta.example !== undefined) {
        const sampleCell = dataSheet.getCell(2 + s, colNumber);
        sampleCell.value = meta.example;
        sampleCell.font = { color: { argb: 'FF475569' }, italic: true };
      }
    }

    // Attach native Excel dropdown validation for enum columns.
    if (meta.kind === 'enum' && meta.values && meta.values.length > 0) {
      const formula = buildEnumListFormula(workbook, meta.values, listColCursor);
      const colLetter = columnNumberToLetter(colNumber);
      const endRow = 1 + validationRowCount;

      for (let r = 2; r <= endRow; r++) {
        dataSheet.getCell(`${colLetter}${r}`).dataValidation = {
          type: 'list',
          allowBlank: !meta.required,
          formulae: [formula],
          showErrorMessage: true,
          errorStyle: 'stop',
          errorTitle: `Invalid ${baseLabel}`,
          error: `Please select a value from the dropdown list for ${baseLabel}.`,
        };
      }
    }
  });

  headerRow.commit();

  if (addInstructionsSheet) {
    const guideSheet = workbook.addWorksheet('Instructions', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });

    const guideHeaders = [
      'Column',
      'Field Key',
      'Type',
      'Required',
      'Unique',
      'Constraints / Allowed Values',
      'Example',
      'Description',
    ];

    const guideHeaderRow = guideSheet.getRow(1);
    guideHeaderRow.height = 22;
    guideHeaders.forEach((title, idx) => {
      const cell = guideHeaderRow.getCell(idx + 1);
      cell.value = title;
      cell.font = { bold: true, color: { argb: headerFontArgb } };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: headerFillArgb },
      };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
    });
    guideHeaderRow.commit();

    schema.columnKeys.forEach((colKey, idx) => {
      const meta = schema.columns[colKey]!.config;
      guideSheet.getRow(idx + 2).values = [
        meta.label ?? colKey,
        colKey,
        meta.kind,
        meta.required ? 'Yes' : 'No',
        meta.unique ? 'Yes' : 'No',
        formatConstraintsSummary(meta),
        meta.example !== undefined ? String(meta.example) : '',
        meta.description ?? '',
      ];
    });

    const guideWidths = [24, 22, 12, 10, 10, 38, 20, 40];
    guideWidths.forEach((w, idx) => {
      guideSheet.getColumn(idx + 1).width = w;
    });
  }

  return workbookToUint8Array(workbook);
}
