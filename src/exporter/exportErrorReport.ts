/**
 * Visual error-highlighted `.xlsx` exporter (`sheetguard/exporter`).
 *
 * Writes failed rows (or the full sheet) back to Excel with red-highlighted
 * failing cells, native Excel cell comments explaining each violation, an
 * optional `__SOURCE_ROW__` column (1-based Excel row number), and an optional
 * `__VALIDATION_ERRORS__` summary column.
 */

import {
  loadExcelJs,
  sanitizeSheetName,
  workbookToUint8Array,
} from '../adapters/exceljs.adapter.js';
import type { ColumnRecord } from '../core/schema/defineSheetSchema.js';
import type { ValidationResult } from '../core/validator/validateWorkbook.js';

export interface ExportErrorReportOptions {
  /** Export only rows with errors or preserve all rows (default: `'invalid-only'`). */
  mode?: 'invalid-only' | 'all-rows';
  /** Apply red background fill, red font, and border to failing cells (default: true). */
  highlightErrorCells?: boolean;
  /** Attach native Excel cell comments (`cell.note`) on every failing cell (default: true). */
  attachCellComments?: boolean;
  /** Append a right-most summary column listing all errors in the row (default: true). */
  appendErrorSummaryColumn?: boolean;
  /** Custom title for the appended error summary column (default: `'__VALIDATION_ERRORS__'`). */
  summaryColumnHeader?: string;
  /**
   * Prepend a `__SOURCE_ROW__` column showing the 1-based Excel row number
   * (`rowIndex + 2`). Defaults to `true` in `'invalid-only'` mode and `false`
   * in `'all-rows'` mode.
   */
  includeOriginalRowNumber?: boolean;
  /** Override output worksheet name. */
  sheetName?: string;
}

const ERROR_FILL = {
  type: 'pattern' as const,
  pattern: 'solid' as const,
  fgColor: { argb: 'FFFEE2E2' },
};

const ERROR_FONT = {
  color: { argb: 'FF991B1B' },
  bold: true,
};

const ERROR_BORDER = {
  top: { style: 'thin' as const, color: { argb: 'FFEF4444' } },
  left: { style: 'thin' as const, color: { argb: 'FFEF4444' } },
  bottom: { style: 'thin' as const, color: { argb: 'FFEF4444' } },
  right: { style: 'thin' as const, color: { argb: 'FFEF4444' } },
};

/**
 * Generates an error-annotated `.xlsx` report as a `Uint8Array` from a `ValidationResult`.
 */
export async function exportErrorReport<TColumns extends ColumnRecord>(
  result: ValidationResult<TColumns>,
  options: ExportErrorReportOptions = {},
): Promise<Uint8Array> {
  const ExcelJS = await loadExcelJs();
  const mode = options.mode ?? 'invalid-only';
  const highlightErrorCells = options.highlightErrorCells ?? true;
  const attachCellComments = options.attachCellComments ?? true;
  const appendErrorSummaryColumn = options.appendErrorSummaryColumn ?? true;
  const summaryColumnHeader = options.summaryColumnHeader ?? '__VALIDATION_ERRORS__';
  const includeSourceRow = options.includeOriginalRowNumber ?? mode === 'invalid-only';

  const workbook = new ExcelJS.Workbook();
  workbook.creator = 'sheetguard';
  workbook.created = new Date();

  const sheetName = sanitizeSheetName(options.sheetName ?? `${result.sheetName}_Errors`, 'Errors');
  const sheet = workbook.addWorksheet(sheetName, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const rawHeaders = result.headers.rawHeaders;
  const colOffset = includeSourceRow ? 1 : 0;

  const outputHeaders: string[] = [];
  if (includeSourceRow) {
    outputHeaders.push('__SOURCE_ROW__');
  }
  outputHeaders.push(...rawHeaders);
  if (appendErrorSummaryColumn) {
    outputHeaders.push(summaryColumnHeader);
  }

  const headerRow = sheet.getRow(1);
  headerRow.height = 24;
  outputHeaders.forEach((title, idx) => {
    const cell = headerRow.getCell(idx + 1);
    cell.value = title;
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: {
        argb:
          appendErrorSummaryColumn && idx === outputHeaders.length - 1
            ? 'FF991B1B'
            : 'FF0F172A',
      },
    };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
  });
  headerRow.commit();

  const rowIndices =
    mode === 'invalid-only'
      ? result.invalidRowIndices
      : Array.from({ length: result.totalRows }, (_, i) => i);

  for (let outIdx = 0; outIdx < rowIndices.length; outIdx++) {
    const srcRowIndex = rowIndices[outIdx]!;
    const rawRow = result.matrix[srcRowIndex] ?? [];
    const rowErrors = result.errors.get(srcRowIndex);
    const excelRow = sheet.getRow(outIdx + 2);

    if (includeSourceRow) {
      // +2 accounts for 1-based Excel indexing and the header row on row 1.
      excelRow.getCell(1).value = srcRowIndex + 2;
    }

    for (let c = 0; c < rawHeaders.length; c++) {
      const cell = excelRow.getCell(colOffset + c + 1);
      cell.value = rawRow[c] ?? '';

      const cellErr = rowErrors?.[c];
      if (cellErr) {
        if (highlightErrorCells) {
          cell.fill = ERROR_FILL;
          cell.font = ERROR_FONT;
          cell.border = ERROR_BORDER;
        }
        if (attachCellComments) {
          cell.note = `[${cellErr.code}] ${cellErr.message}`;
        }
      }
    }

    if (appendErrorSummaryColumn) {
      const summaryCell = excelRow.getCell(outputHeaders.length);
      if (rowErrors) {
        const messages = Object.values(rowErrors).map(
          (err) => `${err.columnKey}: ${err.message}`,
        );
        summaryCell.value = messages.join('; ');
        summaryCell.font = { color: { argb: 'FF991B1B' } };
      } else {
        summaryCell.value = '';
      }
    }

    excelRow.commit();
  }

  outputHeaders.forEach((header, idx) => {
    const isSummary = appendErrorSummaryColumn && idx === outputHeaders.length - 1;
    sheet.getColumn(idx + 1).width = isSummary ? 48 : Math.min(36, Math.max(14, header.length + 4));
  });

  return workbookToUint8Array(workbook);
}
