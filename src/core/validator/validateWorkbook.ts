/**
 * High-throughput chunked validation engine with sparse error storage and O(1)
 * incremental cell patching.
 *
 * Key architectural choices for 100k–1M+ row spreadsheets:
 * 1. Compact `string[][]` matrix avoids duplicating object property keys per row.
 * 2. Sparse `Map<rowIdx, Record<colIdx, CellError>>` allocates zero memory for valid rows.
 * 3. Chunked async slicing yields control to the event loop between batches and checks
 *    `AbortSignal` at every boundary so large imports never freeze the UI or leak work.
 * 4. `patchCell()` re-validates only the edited cell, its dependent `rowRules`, and
 *    any `unique()` peer row affected by the delta.
 */

import { csvAdapter } from '../../adapters/csv.adapter.js';
import { xlsxAdapter } from '../../adapters/xlsx.adapter.js';
import { formatErrorMessage } from '../i18n/messages.js';
import { detectHeaderRowIndex, resolveHeaders } from '../parser/headerResolver.js';
import type {
  ColumnRecord,
  InferColumns,
  RowRule,
  SheetSchema,
} from '../schema/defineSheetSchema.js';
import type {
  CellError,
  DatasetRuleError,
  ErrorMessageCatalog,
  HeaderDiagnostics,
  ParsedSheet,
  ParseSheetOptions,
  SparseErrorMap,
  ValidationProgress,
  WorkbookAdapter,
  WorkbookInput,
} from '../types.js';
import { ColumnUniqueIndex } from './uniqueIndex.js';

export interface ValidateWorkbookOptions extends ParseSheetOptions {
  /** Custom WorkbookAdapter; overrides automatic `.csv`/`.xlsx` format detection. */
  adapter?: WorkbookAdapter;
  /** Explicit format hint when passing a raw ArrayBuffer or Uint8Array. */
  format?: 'csv' | 'xlsx';
  /** Rows processed per event-loop slice (defaults to 10,000). */
  chunkSize?: number;
  /** Cooperative cancellation signal checked at every chunk boundary. */
  signal?: AbortSignal;
  /** Live progress callback fired after parsing and after each chunk. */
  onProgress?: (progress: ValidationProgress) => void;
  /** Custom or localized error message overrides keyed by ErrorCode. */
  messages?: ErrorMessageCatalog;
  /** Explicit column remappings (`colIndex -> columnKey`) applied before validation. */
  manualMapping?: Readonly<Record<number, string>>;
  /**
   * Explicit 0-based worksheet row index containing column headers.
   * When omitted, SheetGuard automatically scans up to `headerScanRows` (default 15)
   * to skip report banners, company titles, or blank leading rows.
   */
  headerRowIndex?: number;
  /** Maximum leading rows scanned for automatic header detection (default: 15). */
  headerScanRows?: number;
}

export interface PatchCellResult {
  rowIndex: number;
  colIndex: number;
  /** Row indices whose error state changed (includes duplicate peer rows if any). */
  affectedRows: number[];
  /** Updated error on the patched cell, or `null` if the cell is now valid. */
  cellError: CellError | null;
}

export interface ValidationResult<TColumns extends ColumnRecord> {
  readonly schema: SheetSchema<TColumns>;
  readonly sheetName: string;
  readonly headers: HeaderDiagnostics;
  readonly matrix: string[][];
  readonly errors: SparseErrorMap;
  readonly datasetErrors: DatasetRuleError[];
  readonly totalRows: number;
  readonly validRowCount: number;
  readonly invalidRowCount: number;
  readonly errorCellCount: number;
  readonly invalidRowIndices: number[];
  readonly isValid: boolean;

  /**
   * Materializes strongly-typed row objects from the compact matrix on demand.
   * Pass `{ onlyValid: true }` to skip rows with active validation errors.
   */
  toTypedRows(options?: { onlyValid?: boolean }): InferColumns<TColumns>[];

  /**
   * Mutates a single cell in-place and incrementally re-validates only the cell,
   * affected cross-column row rules, and dataset uniqueness peers in O(1) time.
   */
  patchCell(rowIndex: number, colIndex: number, newValue: string): PatchCellResult;

  /**
   * Removes one or more 0-based data rows from the in-memory matrix and returns
   * a freshly re-validated `ValidationResult` with updated error and uniqueness indices.
   */
  deleteRows(rowIndices: readonly number[]): Promise<ValidationResult<TColumns>>;

  /**
   * Re-resolves headers using new manual mappings and re-validates the already-parsed
   * in-memory matrix without re-reading the original file.
   */
  patchColumnMapping(
    manualMapping: Readonly<Record<number, string>>,
  ): Promise<ValidationResult<TColumns>>;
}

const DEFAULT_CHUNK_SIZE = 10_000;

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    const reason = signal.reason;
    if (reason instanceof Error) {
      throw reason;
    }
    const err = new Error('Validation aborted');
    err.name = 'AbortError';
    throw err;
  }
}

function yieldToEventLoop(): Promise<void> {
  return new Promise((resolve) => {
    setTimeout(resolve, 0);
  });
}

function detectAdapter(
  input: WorkbookInput,
  options: ValidateWorkbookOptions,
): WorkbookAdapter {
  if (options.adapter) {
    return options.adapter;
  }
  if (options.format === 'csv') {
    return csvAdapter;
  }
  if (options.format === 'xlsx') {
    return xlsxAdapter;
  }
  if (typeof input === 'string') {
    return csvAdapter;
  }
  if (typeof File !== 'undefined' && input instanceof File) {
    const lowerName = input.name.toLowerCase();
    if (lowerName.endsWith('.csv') || input.type === 'text/csv') {
      return csvAdapter;
    }
    return xlsxAdapter;
  }
  if (typeof Blob !== 'undefined' && input instanceof Blob && input.type === 'text/csv') {
    return csvAdapter;
  }
  // Default binary buffers to SheetJS.
  return xlsxAdapter;
}

/**
 * Sets a cell error in the sparse map and returns the delta in total error cells.
 */
function setCellError(errors: SparseErrorMap, error: CellError): number {
  let rowRecord = errors.get(error.rowIndex);
  if (!rowRecord) {
    rowRecord = {};
    errors.set(error.rowIndex, rowRecord);
  }
  const existed = rowRecord[error.colIndex] !== undefined;
  rowRecord[error.colIndex] = error;
  return existed ? 0 : 1;
}

/**
 * Removes a cell error from the sparse map and prunes empty row entries so valid
 * rows stay completely absent from the map. Returns the delta in error cell count.
 */
function clearCellError(errors: SparseErrorMap, rowIndex: number, colIndex: number): number {
  const rowRecord = errors.get(rowIndex);
  if (!rowRecord || rowRecord[colIndex] === undefined) {
    return 0;
  }
  delete rowRecord[colIndex];
  if (Object.keys(rowRecord).length === 0) {
    errors.delete(rowIndex);
  }
  return -1;
}

/**
 * Evaluates all mapped cells and rowRules for a parsed sheet using chunked slicing.
 */
async function validateParsedSheet<TColumns extends ColumnRecord>(
  parsed: ParsedSheet,
  schema: SheetSchema<TColumns>,
  options: ValidateWorkbookOptions,
): Promise<ValidationResult<TColumns>> {
  const chunkSize = Math.max(1, options.chunkSize ?? DEFAULT_CHUNK_SIZE);
  const messages = options.messages;
  const signal = options.signal;
  const onProgress = options.onProgress;

  throwIfAborted(signal);

  const scanLimit = options.headerScanRows ?? 15;
  const candidateRows: string[][] = [parsed.headers, ...parsed.rows.slice(0, Math.max(0, scanLimit - 1))];
  const detectedHeaderRowIndex =
    options.headerRowIndex !== undefined
      ? Math.max(0, options.headerRowIndex)
      : detectHeaderRowIndex(candidateRows, schema, scanLimit);

  const effectiveHeaders =
    detectedHeaderRowIndex === 0
      ? parsed.headers
      : (parsed.rows[detectedHeaderRowIndex - 1] ?? parsed.headers);

  const effectiveRows =
    detectedHeaderRowIndex === 0
      ? parsed.rows
      : parsed.rows.slice(detectedHeaderRowIndex);

  const headers = resolveHeaders(effectiveHeaders, schema, {
    manualMapping: options.manualMapping,
    headerRowIndex: detectedHeaderRowIndex,
  });

  const matrix = effectiveRows;
  const totalRows = matrix.length;
  const errors: SparseErrorMap = new Map();
  let errorCellCount = 0;

  // Precompute dense arrays of mapped columns for cache-friendly inner loops.
  const mappedColumns: Array<{ colKey: keyof TColumns & string; colIndex: number }> = [];
  const uniqueIndices = new Map<string, ColumnUniqueIndex>();

  for (const colKey of schema.columnKeys) {
    const colIndex = headers.columnKeyToIndex.get(colKey);
    if (colIndex === undefined) continue;
    mappedColumns.push({ colKey, colIndex });

    if (schema.columns[colKey]?.config.unique) {
      uniqueIndices.set(colKey, new ColumnUniqueIndex());
    }
  }

  /**
   * Builds a partial coerced row object for cross-column `rowRules` evaluation.
   */
  const coerceRowForRules = (rowIndex: number): Partial<InferColumns<TColumns>> => {
    const rawRow = matrix[rowIndex] ?? [];
    const coerced: Record<string, unknown> = {};
    for (let i = 0; i < mappedColumns.length; i++) {
      const entry = mappedColumns[i]!;
      const colDef = schema.columns[entry.colKey];
      if (!colDef) continue;
      const rawValue = rawRow[entry.colIndex] ?? '';
      const res = colDef.validateCell(rawValue, entry.colKey, messages);
      if (res.ok) {
        coerced[entry.colKey] = res.value;
      }
    }
    return coerced as Partial<InferColumns<TColumns>>;
  };

  /**
   * Evaluates a subset of rowRules on a single row and writes violations into `errors`.
   */
  const applyRowRules = (
    rowIndex: number,
    rules: readonly RowRule<TColumns>[],
    coercedRow: Partial<InferColumns<TColumns>>,
  ) => {
    const rawRow = matrix[rowIndex] ?? [];
    for (let r = 0; r < rules.length; r++) {
      const rule = rules[r]!;
      const outcome = rule.validate(coercedRow, rowIndex);
      if (!outcome) continue;

      const violations = Array.isArray(outcome) ? outcome : [outcome];
      for (const violation of violations) {
        const targetColIndex = headers.columnKeyToIndex.get(violation.column);
        if (targetColIndex === undefined) continue;
        // Preserve column-level errors (e.g. REQUIRED / INVALID_DATE) over row-rule errors.
        const existing = errors.get(rowIndex)?.[targetColIndex];
        if (existing && existing.code !== 'ROW_RULE_FAILED') {
          continue;
        }
        errorCellCount += setCellError(errors, {
          code: 'ROW_RULE_FAILED',
          message: violation.message,
          rowIndex,
          colIndex: targetColIndex,
          columnKey: violation.column,
          rawValue: rawRow[targetColIndex] ?? '',
          ruleId: rule.id,
        });
      }
    }
  };

  // Chunked main validation loop.
  for (let start = 0; start < totalRows; start += chunkSize) {
    throwIfAborted(signal);
    const end = Math.min(start + chunkSize, totalRows);

    for (let rowIndex = start; rowIndex < end; rowIndex++) {
      const rawRow = matrix[rowIndex] ?? [];
      const coercedRow: Record<string, unknown> = {};

      for (let m = 0; m < mappedColumns.length; m++) {
        const { colKey, colIndex } = mappedColumns[m]!;
        const colDef = schema.columns[colKey]!;
        const rawValue = rawRow[colIndex] ?? '';
        const outcome = colDef.validateCell(rawValue, colKey, messages);

        if (!outcome.ok) {
          errorCellCount += setCellError(errors, {
            code: outcome.code,
            message: outcome.message,
            rowIndex,
            colIndex,
            columnKey: colKey,
            rawValue,
          });
          continue;
        }

        coercedRow[colKey] = outcome.value;

        // Track dataset uniqueness in O(1) time.
        if (outcome.uniqueKey !== undefined) {
          const uniqueIdx = uniqueIndices.get(colKey);
          if (uniqueIdx) {
            const dupResult = uniqueIdx.add(rowIndex, outcome.uniqueKey);
            if (dupResult.isDuplicate) {
              const label = colDef.config.label ?? colKey;
              errorCellCount += setCellError(errors, {
                code: 'DUPLICATE_VALUE',
                message: formatErrorMessage(
                  'DUPLICATE_VALUE',
                  { columnKey: colKey, label, rawValue },
                  messages,
                ),
                rowIndex,
                colIndex,
                columnKey: colKey,
                rawValue,
              });

              if (dupResult.newlyFlaggedPeerRowIndex !== undefined) {
                const peerRowIdx = dupResult.newlyFlaggedPeerRowIndex;
                const peerRaw = matrix[peerRowIdx]?.[colIndex] ?? rawValue;
                errorCellCount += setCellError(errors, {
                  code: 'DUPLICATE_VALUE',
                  message: formatErrorMessage(
                    'DUPLICATE_VALUE',
                    { columnKey: colKey, label, rawValue: peerRaw },
                    messages,
                  ),
                  rowIndex: peerRowIdx,
                  colIndex,
                  columnKey: colKey,
                  rawValue: peerRaw,
                });
              }
            }
          }
        }
      }

      if (schema.rowRules.length > 0) {
        applyRowRules(rowIndex, schema.rowRules, coercedRow as Partial<InferColumns<TColumns>>);
      }
    }

    if (onProgress) {
      const percent = totalRows === 0 ? 100 : Math.min(100, Math.round((end / totalRows) * 100));
      onProgress({
        phase: end >= totalRows ? 'complete' : 'validating',
        processedRows: end,
        totalRows,
        percent,
        errorCells: errorCellCount,
      });
    }

    if (end < totalRows) {
      await yieldToEventLoop();
    }
  }

  if (totalRows === 0 && onProgress) {
    onProgress({
      phase: 'complete',
      processedRows: 0,
      totalRows: 0,
      percent: 100,
      errorCells: 0,
    });
  }

  const computeDatasetErrors = (): DatasetRuleError[] => {
    const out: DatasetRuleError[] = [];
    const invalidCount = errors.size;
    const ctx = {
      rowCount: totalRows,
      validRowCount: totalRows - invalidCount,
      invalidRowCount: invalidCount,
      headers,
    };
    for (const rule of schema.datasetRules) {
      const msg = rule.validate(ctx);
      if (msg) {
        out.push({ ruleId: rule.id, message: msg });
      }
    }
    return out;
  };

  let datasetErrors = computeDatasetErrors();

  const result: ValidationResult<TColumns> = {
    schema,
    sheetName: parsed.sheetName,
    headers,
    matrix,
    errors,
    get datasetErrors() {
      return datasetErrors;
    },
    totalRows,
    get invalidRowCount() {
      return errors.size;
    },
    get validRowCount() {
      return totalRows - errors.size;
    },
    get errorCellCount() {
      return errorCellCount;
    },
    get invalidRowIndices() {
      return Array.from(errors.keys()).sort((a, b) => a - b);
    },
    get isValid() {
      return (
        headers.missingRequired.length === 0 &&
        errors.size === 0 &&
        datasetErrors.length === 0
      );
    },

    toTypedRows(rowOptions = {}) {
      const onlyValid = rowOptions.onlyValid ?? false;
      const typedRows: InferColumns<TColumns>[] = [];

      for (let rowIndex = 0; rowIndex < totalRows; rowIndex++) {
        if (onlyValid && errors.has(rowIndex)) {
          continue;
        }
        const rawRow = matrix[rowIndex] ?? [];
        const obj: Record<string, unknown> = {};

        for (let m = 0; m < mappedColumns.length; m++) {
          const { colKey, colIndex } = mappedColumns[m]!;
          const colDef = schema.columns[colKey]!;
          const res = colDef.validateCell(rawRow[colIndex] ?? '', colKey, messages);
          obj[colKey] = res.ok ? res.value : undefined;
        }

        typedRows.push(obj as InferColumns<TColumns>);
      }

      return typedRows;
    },

    patchCell(rowIndex: number, colIndex: number, newValue: string): PatchCellResult {
      if (rowIndex < 0 || rowIndex >= totalRows) {
        throw new RangeError(`Row index ${rowIndex} out of bounds [0, ${totalRows})`);
      }

      let row = matrix[rowIndex];
      if (!row) {
        row = [];
        matrix[rowIndex] = row;
      }
      row[colIndex] = newValue;

      const affected = new Set<number>([rowIndex]);
      const colKey = headers.indexToColumnKey.get(colIndex);

      if (!colKey) {
        return { rowIndex, colIndex, affectedRows: [rowIndex], cellError: null };
      }

      const colDef = schema.columns[colKey]!;
      const label = colDef.config.label ?? colKey;

      // 1. Remove previous uniqueness registration for this cell and clear sole survivor if needed.
      const uniqueIdx = uniqueIndices.get(colKey);
      if (uniqueIdx) {
        const removed = uniqueIdx.remove(rowIndex);
        if (removed.clearedPeerRowIndex !== undefined) {
          const peerRow = removed.clearedPeerRowIndex;
          const peerErr = errors.get(peerRow)?.[colIndex];
          if (peerErr?.code === 'DUPLICATE_VALUE') {
            errorCellCount += clearCellError(errors, peerRow, colIndex);
            affected.add(peerRow);
          }
        }
      }

      // 2. Clear previous error on the patched cell before re-evaluating.
      errorCellCount += clearCellError(errors, rowIndex, colIndex);

      // 3. Re-validate the single patched cell.
      const outcome = colDef.validateCell(newValue, colKey, messages);
      if (!outcome.ok) {
        errorCellCount += setCellError(errors, {
          code: outcome.code,
          message: outcome.message,
          rowIndex,
          colIndex,
          columnKey: colKey,
          rawValue: newValue,
        });
      } else if (outcome.uniqueKey !== undefined && uniqueIdx) {
        const added = uniqueIdx.add(rowIndex, outcome.uniqueKey);
        if (added.isDuplicate) {
          errorCellCount += setCellError(errors, {
            code: 'DUPLICATE_VALUE',
            message: formatErrorMessage(
              'DUPLICATE_VALUE',
              { columnKey: colKey, label, rawValue: newValue },
              messages,
            ),
            rowIndex,
            colIndex,
            columnKey: colKey,
            rawValue: newValue,
          });

          if (added.newlyFlaggedPeerRowIndex !== undefined) {
            const peerRow = added.newlyFlaggedPeerRowIndex;
            const peerRaw = matrix[peerRow]?.[colIndex] ?? newValue;
            errorCellCount += setCellError(errors, {
              code: 'DUPLICATE_VALUE',
              message: formatErrorMessage(
                'DUPLICATE_VALUE',
                { columnKey: colKey, label, rawValue: peerRaw },
                messages,
              ),
              rowIndex: peerRow,
              colIndex,
              columnKey: colKey,
              rawValue: peerRaw,
            });
            affected.add(peerRow);
          }
        }
      }

      // 4. Re-evaluate only the rowRules that depend on this column.
      const dependentRules = schema.rowRulesByColumn.get(colKey);
      if (dependentRules && dependentRules.length > 0) {
        // Clear previous ROW_RULE_FAILED errors emitted by these dependent rules.
        const dependentRuleIds = new Set(dependentRules.map((r) => r.id));
        const rowErrRecord = errors.get(rowIndex);
        if (rowErrRecord) {
          for (const [errColIdxStr, cellErr] of Object.entries(rowErrRecord)) {
            if (cellErr.code === 'ROW_RULE_FAILED' && cellErr.ruleId && dependentRuleIds.has(cellErr.ruleId)) {
              errorCellCount += clearCellError(errors, rowIndex, Number(errColIdxStr));
            }
          }
        }

        const coercedRow = coerceRowForRules(rowIndex);
        applyRowRules(rowIndex, dependentRules, coercedRow);
      }

      if (schema.datasetRules.length > 0) {
        datasetErrors = computeDatasetErrors();
      }

      return {
        rowIndex,
        colIndex,
        affectedRows: Array.from(affected),
        cellError: errors.get(rowIndex)?.[colIndex] ?? null,
      };
    },

    deleteRows(rowIndices: readonly number[]) {
      const toRemove = new Set(rowIndices.filter((idx) => idx >= 0 && idx < matrix.length));
      if (toRemove.size === 0) {
        return Promise.resolve(result);
      }
      const nextRows = matrix.filter((_, idx) => !toRemove.has(idx));
      return validateParsedSheet(
        {
          sheetName: parsed.sheetName,
          headers: effectiveHeaders,
          rows: nextRows,
        },
        schema,
        {
          ...options,
          headerRowIndex: 0,
        },
      );
    },

    patchColumnMapping(manualMapping) {
      return validateParsedSheet(parsed, schema, {
        ...options,
        manualMapping,
      });
    },
  };

  return result;
}

/**
 * Parses and validates a spreadsheet input (`.xlsx`, `.xls`, `.csv`, `File`,
 * `ArrayBuffer`, `Uint8Array`, or raw CSV string) against a `SheetSchema`.
 */
export async function validateWorkbook<TColumns extends ColumnRecord>(
  input: WorkbookInput,
  schema: SheetSchema<TColumns>,
  options: ValidateWorkbookOptions = {},
): Promise<ValidationResult<TColumns>> {
  throwIfAborted(options.signal);

  options.onProgress?.({
    phase: 'parsing',
    processedRows: 0,
    totalRows: 0,
    percent: 0,
    errorCells: 0,
  });

  const adapter = detectAdapter(input, options);
  const parsed = await adapter.parse(input, {
    sheetName: options.sheetName ?? schema.sheetName,
    sheetIndex: options.sheetIndex,
  });

  return validateParsedSheet(parsed, schema, options);
}
