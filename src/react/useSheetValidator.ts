/**
 * Headless React/Next.js hook (`useSheetValidator`) for spreadsheet upload,
 * chunked validation, O(1) cell repair with Undo/Redo, column remapping, and
 * one-click template/report downloads.
 *
 * UI-agnostic by design: plug `result.matrix` and `result.errors` into shadcn/ui,
 * TanStack Virtual, MUI, or plain HTML tables.
 */

import { useCallback, useEffect, useRef, useState } from 'react';
import type { ColumnRecord, SheetSchema } from '../core/schema/defineSheetSchema.js';
import type {
  ErrorMessageCatalog,
  ValidationProgress,
  WorkbookAdapter,
  WorkbookInput,
} from '../core/types.js';
import {
  validateWorkbook,
  type PatchCellResult,
  type ValidateWorkbookOptions,
  type ValidationResult,
} from '../core/validator/validateWorkbook.js';
import type { ExportCleanWorkbookOptions } from '../exporter/exportCleanWorkbook.js';
import type { ExportErrorReportOptions } from '../exporter/exportErrorReport.js';
import type { GenerateTemplateOptions } from '../template/generateTemplate.js';

export type ValidatorStatus = 'idle' | 'parsing' | 'validating' | 'ready' | 'error';

export interface UseSheetValidatorOptions {
  /** Rows processed per chunk slice (defaults to 10,000). */
  chunkSize?: number;
  /** Custom or localized error messages. */
  messages?: ErrorMessageCatalog;
  /** Custom WorkbookAdapter override. */
  adapter?: WorkbookAdapter;
  /** Maximum Undo/Redo entries retained in memory (defaults to 200). */
  maxHistory?: number;
}

export interface CellEditEntry {
  id: string;
  rowIndex: number;
  colIndex: number;
  columnKey?: string;
  columnLabel: string;
  previousValue: string;
  nextValue: string;
  timestamp: number;
}

const INITIAL_PROGRESS: ValidationProgress = {
  phase: 'parsing',
  processedRows: 0,
  totalRows: 0,
  percent: 0,
  errorCells: 0,
};

function triggerBrowserDownload(bytes: Uint8Array, filename: string, mimeType: string): void {
  if (typeof document === 'undefined' || typeof URL === 'undefined') {
    throw new Error('sheetguard/react: Browser download helpers can only run in a client environment');
  }
  const bufferCopy = new Uint8Array(bytes);
  const blob = new Blob([bufferCopy], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = filename;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  // Defer revocation slightly so Safari/Firefox finish initiating the download.
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const CSV_MIME = 'text/csv;charset=utf-8';

/**
 * React hook managing the full validation and repair lifecycle for a `SheetSchema`.
 */
export function useSheetValidator<TColumns extends ColumnRecord>(
  schema: SheetSchema<TColumns>,
  options: UseSheetValidatorOptions = {},
) {
  const maxHistory = options.maxHistory ?? 200;

  const [status, setStatus] = useState<ValidatorStatus>('idle');
  const [progress, setProgress] = useState<ValidationProgress>(INITIAL_PROGRESS);
  const [result, setResult] = useState<ValidationResult<TColumns> | null>(null);
  const [error, setError] = useState<Error | null>(null);
  /**
   * Monotonic counter incremented on in-place cell mutations (`patchCell`, `undo`,
   * `redo`) so virtualized grids re-render without cloning the `string[][]` matrix.
   */
  const [revision, setRevision] = useState(0);
  const [canUndo, setCanUndo] = useState(false);
  const [canRedo, setCanRedo] = useState(false);
  const [editHistory, setEditHistory] = useState<readonly CellEditEntry[]>([]);

  const abortRef = useRef<AbortController | null>(null);
  const runIdRef = useRef(0);
  const editSeqRef = useRef(0);
  const resultRef = useRef<ValidationResult<TColumns> | null>(null);
  const undoStackRef = useRef<CellEditEntry[]>([]);
  const redoStackRef = useRef<CellEditEntry[]>([]);

  const syncHistoryFlags = useCallback(() => {
    setCanUndo(undoStackRef.current.length > 0);
    setCanRedo(redoStackRef.current.length > 0);
    setEditHistory([...undoStackRef.current]);
  }, []);

  const clearHistory = useCallback(() => {
    undoStackRef.current = [];
    redoStackRef.current = [];
    syncHistoryFlags();
  }, [syncHistoryFlags]);

  // Abort any in-flight validation when the component unmounts.
  useEffect(() => {
    return () => {
      abortRef.current?.abort();
    };
  }, []);

  const cancel = useCallback(() => {
    abortRef.current?.abort();
    abortRef.current = null;
    setStatus((prev) => (prev === 'parsing' || prev === 'validating' ? 'idle' : prev));
  }, []);

  const reset = useCallback(() => {
    abortRef.current?.abort();
    abortRef.current = null;
    resultRef.current = null;
    clearHistory();
    setResult(null);
    setError(null);
    setProgress(INITIAL_PROGRESS);
    setStatus('idle');
    setRevision((r) => r + 1);
  }, [clearHistory]);

  const validateFile = useCallback(
    async (
      input: WorkbookInput,
      callOptions?: Omit<ValidateWorkbookOptions, 'signal' | 'onProgress'>,
    ): Promise<ValidationResult<TColumns> | null> => {
      abortRef.current?.abort();
      const controller = new AbortController();
      abortRef.current = controller;
      const runId = ++runIdRef.current;

      setError(null);
      setStatus('parsing');
      setProgress(INITIAL_PROGRESS);
      clearHistory();

      try {
        const nextResult = await validateWorkbook(input, schema, {
          chunkSize: options.chunkSize,
          messages: options.messages,
          adapter: options.adapter,
          ...callOptions,
          signal: controller.signal,
          onProgress: (snapshot) => {
            if (runId !== runIdRef.current) return;
            setProgress(snapshot);
            if (snapshot.phase === 'validating') {
              setStatus('validating');
            }
          },
        });

        if (runId !== runIdRef.current) {
          return null;
        }

        resultRef.current = nextResult;
        setResult(nextResult);
        setStatus('ready');
        setRevision((r) => r + 1);
        return nextResult;
      } catch (err) {
        if (runId !== runIdRef.current) {
          return null;
        }
        if (err instanceof Error && err.name === 'AbortError') {
          return null;
        }
        const normalized = err instanceof Error ? err : new Error(String(err));
        setError(normalized);
        setStatus('error');
        return null;
      }
    },
    [schema, options.chunkSize, options.messages, options.adapter, clearHistory],
  );

  const patchCell = useCallback(
    (rowIndex: number, colIndex: number, newValue: string): PatchCellResult | null => {
      const current = resultRef.current;
      if (!current) return null;

      const previousValue = current.matrix[rowIndex]?.[colIndex] ?? '';
      if (previousValue === newValue) {
        return {
          rowIndex,
          colIndex,
          affectedRows: [],
          cellError: current.errors.get(rowIndex)?.[colIndex] ?? null,
        };
      }

      const patchOutcome = current.patchCell(rowIndex, colIndex, newValue);
      const colKey = current.headers.indexToColumnKey.get(colIndex);
      const colLabel =
        (colKey ? current.schema.columns[colKey]?.config.label : undefined) ??
        current.headers.rawHeaders[colIndex] ??
        `Col ${colIndex + 1}`;

      undoStackRef.current.push({
        id: `edit-${++editSeqRef.current}`,
        rowIndex,
        colIndex,
        columnKey: colKey,
        columnLabel: colLabel,
        previousValue,
        nextValue: newValue,
        timestamp: Date.now(),
      });
      if (undoStackRef.current.length > maxHistory) {
        undoStackRef.current.shift();
      }
      redoStackRef.current = [];
      syncHistoryFlags();
      setRevision((r) => r + 1);

      return patchOutcome;
    },
    [maxHistory, syncHistoryFlags],
  );

  const undo = useCallback((): PatchCellResult | null => {
    const current = resultRef.current;
    const entry = undoStackRef.current.pop();
    if (!current || !entry) return null;

    const patchOutcome = current.patchCell(entry.rowIndex, entry.colIndex, entry.previousValue);
    redoStackRef.current.push(entry);
    syncHistoryFlags();
    setRevision((r) => r + 1);
    return patchOutcome;
  }, [syncHistoryFlags]);

  const redo = useCallback((): PatchCellResult | null => {
    const current = resultRef.current;
    const entry = redoStackRef.current.pop();
    if (!current || !entry) return null;

    const patchOutcome = current.patchCell(entry.rowIndex, entry.colIndex, entry.nextValue);
    undoStackRef.current.push(entry);
    syncHistoryFlags();
    setRevision((r) => r + 1);
    return patchOutcome;
  }, [syncHistoryFlags]);

  const revertEdit = useCallback(
    (editId: string): PatchCellResult | null => {
      const current = resultRef.current;
      if (!current) return null;
      const idx = undoStackRef.current.findIndex((item) => item.id === editId);
      if (idx === -1) return null;
      const [entry] = undoStackRef.current.splice(idx, 1);
      if (!entry) return null;

      const patchOutcome = current.patchCell(entry.rowIndex, entry.colIndex, entry.previousValue);
      redoStackRef.current.push(entry);
      syncHistoryFlags();
      setRevision((r) => r + 1);
      return patchOutcome;
    },
    [syncHistoryFlags],
  );

  const deleteRows = useCallback(
    async (rowIndices: readonly number[]): Promise<ValidationResult<TColumns> | null> => {
      const current = resultRef.current;
      if (!current || rowIndices.length === 0) return current;
      const next = await current.deleteRows(rowIndices);
      resultRef.current = next;
      clearHistory();
      setResult(next);
      setRevision((r) => r + 1);
      return next;
    },
    [clearHistory],
  );

  const patchColumnMapping = useCallback(
    async (
      manualMapping: Readonly<Record<number, string>>,
    ): Promise<ValidationResult<TColumns> | null> => {
      const current = resultRef.current;
      if (!current) return null;

      setStatus('validating');
      clearHistory();
      const remapped = await current.patchColumnMapping(manualMapping);
      resultRef.current = remapped;
      setResult(remapped);
      setStatus('ready');
      setRevision((r) => r + 1);
      return remapped;
    },
    [clearHistory],
  );

  const downloadTemplate = useCallback(
    async (filename?: string, templateOptions?: GenerateTemplateOptions): Promise<void> => {
      const { generateTemplate } = await import('../template/generateTemplate.js');
      const bytes = await generateTemplate(schema, templateOptions);
      triggerBrowserDownload(bytes, filename ?? `${schema.id}-template.xlsx`, XLSX_MIME);
    },
    [schema],
  );

  const downloadErrorReport = useCallback(
    async (filename?: string, reportOptions?: ExportErrorReportOptions): Promise<void> => {
      const current = resultRef.current;
      if (!current) return;
      const { exportErrorReport } = await import('../exporter/exportErrorReport.js');
      const bytes = await exportErrorReport(current, reportOptions);
      triggerBrowserDownload(bytes, filename ?? `${schema.id}-errors.xlsx`, XLSX_MIME);
    },
    [schema.id],
  );

  const downloadCleanWorkbook = useCallback(
    async (filename?: string, exportOptions?: ExportCleanWorkbookOptions): Promise<void> => {
      const current = resultRef.current;
      if (!current) return;
      const { exportCleanWorkbook } = await import('../exporter/exportCleanWorkbook.js');
      const format = exportOptions?.format ?? 'xlsx';
      const bytes = await exportCleanWorkbook(current, exportOptions);
      const ext = format === 'csv' ? 'csv' : 'xlsx';
      const mime = format === 'csv' ? CSV_MIME : XLSX_MIME;
      triggerBrowserDownload(bytes, filename ?? `${schema.id}-clean.${ext}`, mime);
    },
    [schema.id],
  );

  return {
    status,
    progress,
    result,
    error,
    revision,
    canUndo,
    canRedo,
    editHistory,
    editCount: editHistory.length,
    validateFile,
    patchCell,
    deleteRows,
    patchColumnMapping,
    undo,
    redo,
    revertEdit,
    downloadTemplate,
    downloadErrorReport,
    downloadCleanWorkbook,
    cancel,
    reset,
  };
}
