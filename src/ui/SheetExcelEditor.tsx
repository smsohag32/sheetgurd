/**
 * Flagship all-in-one, overrideable Microsoft Excel-grade Spreadsheet Editor & Viewer
 * (`<SheetExcelEditor />`).
 *
 * Built into `sheetguard/ui` as the default drop-in spreadsheet experience while
 * keeping every region cleanly overrideable via render props (`renderHeader`,
 * `renderToolbarActions`, `renderFooterActions`, `renderEmptyState`) and styling
 * slots (`classNames`, `styles`, `unstyled`, `theme`).
 *
 * Automatically inherits the host application's theme tokens (`--primary`, `--radius`,
 * `--card`, `--border`, `--foreground`, `.dark`) so it looks native inside shadcn/ui,
 * Tailwind, Next.js, or custom enterprise design systems out of the box.
 */

import { useEffect, useRef, type ReactNode } from 'react';
import type {
  ColumnRecord,
  InferColumns,
  SheetSchema,
} from '../core/schema/defineSheetSchema.js';
import type { ErrorMessageCatalog, WorkbookAdapter, WorkbookInput } from '../core/types.js';
import type { ValidationResult } from '../core/validator/validateWorkbook.js';
import {
  useSheetValidator,
  type CellEditEntry,
  type ValidatorStatus,
} from '../react/useSheetValidator.js';
import { ColumnMapper } from './ColumnMapper.js';
import { SheetDropzone } from './SheetDropzone.js';
import { SheetGrid, type GridFilterMode } from './SheetGrid.js';
import { slotProps, type SheetGuardStylingProps } from './types.js';

/** Live controller context passed to every `SheetExcelEditor` render override slot. */
export interface SheetExcelEditorContext<TColumns extends ColumnRecord> {
  status: ValidatorStatus;
  result: ValidationResult<TColumns> | null;
  revision: number;
  canUndo: boolean;
  canRedo: boolean;
  editHistory: readonly CellEditEntry[];
  validateFile: (input: WorkbookInput) => Promise<ValidationResult<TColumns> | null>;
  patchCell: (rowIndex: number, colIndex: number, newValue: string) => void;
  deleteRows: (rowIndices: readonly number[]) => Promise<ValidationResult<TColumns> | null>;
  undo: () => void;
  redo: () => void;
  reset: () => void;
  downloadTemplate: () => Promise<void>;
  downloadErrorReport: () => Promise<void>;
  downloadCleanWorkbook: () => Promise<void>;
}

export interface SheetExcelEditorProps<TColumns extends ColumnRecord>
  extends SheetGuardStylingProps {
  schema: SheetSchema<TColumns>;
  /** Custom heading (defaults to `schema.title`). */
  title?: string;
  /** Optional subtitle displayed beneath the heading. */
  subtitle?: string;
  /** Optional pre-staged file to validate immediately on mount. */
  initialFile?: File | null;
  /** Invoked when the user clicks the primary submit CTA with clean typed rows. */
  onComplete?: (rows: InferColumns<TColumns>[]) => void | Promise<void>;
  /** Invoked with a ready-to-upload clean `.xlsx` / `.csv` `File` containing valid rows. */
  onAttachCleanFile?: (payload: {
    file: File;
    result: ValidationResult<TColumns>;
  }) => void | Promise<void>;
  /** Optional custom template download handler. */
  onDownloadTemplate?: () => void | Promise<void>;
  /** Optional cancel callback rendering a Cancel button in the header. */
  onCancel?: () => void;
  /** Label for the primary submit button (default: `'Import Valid Rows'`). */
  submitLabel?: string;
  /** Allow submitting valid rows even when some rows still have errors (default: `false`). */
  allowPartialSubmit?: boolean;
  /** Show the Download Template button in the dropzone (default: `true`). */
  showTemplateDownload?: boolean;
  /** Show sticky `Check / Status` column (`Valid` / `N err` pills) beside row numbers (default: `true`). */
  showStatusColumn?: boolean;
  /** Show column type badges (`STR`, `NUM`, `DATE`, `ENUM`) in Row 1 headers (default: `true`). */
  showTypeBadges?: boolean;
  /** Lock the grid to read-only Excel Viewer mode (default: `false`). */
  readOnly?: boolean;
  /** Initial filter tab (`'all'` by default). */
  defaultFilterMode?: GridFilterMode;
  /** Max viewport height in px for the virtualized grid (default: `520`). */
  height?: number;
  /** Fixed row height in px for the virtual scroll engine (default: `34`). */
  rowHeight?: number;
  /** Rows processed per validation chunk (default: `10,000`). */
  chunkSize?: number;
  /** Custom or localized error messages. */
  messages?: ErrorMessageCatalog;
  /** Custom WorkbookAdapter override. */
  adapter?: WorkbookAdapter;
  /** Override the top header bar completely. */
  renderHeader?: (ctx: SheetExcelEditorContext<TColumns>) => ReactNode;
  /** Inject custom buttons into the Excel grid toolbar (e.g. Auto-Fix actions). */
  renderToolbarActions?: (ctx: SheetExcelEditorContext<TColumns>) => ReactNode;
  /** Override the bottom export/submit footer bar completely. */
  renderFooterActions?: (ctx: SheetExcelEditorContext<TColumns>) => ReactNode;
  /** Override the initial empty/dropzone state completely. */
  renderEmptyState?: (ctx: SheetExcelEditorContext<TColumns>) => ReactNode;
}

const numberFmt = new Intl.NumberFormat();

export function SheetExcelEditor<TColumns extends ColumnRecord>({
  schema,
  title,
  subtitle,
  initialFile,
  onComplete,
  onAttachCleanFile,
  onDownloadTemplate,
  onCancel,
  submitLabel = 'Import Valid Rows',
  allowPartialSubmit = false,
  showTemplateDownload = true,
  showStatusColumn = true,
  showTypeBadges = true,
  readOnly = false,
  defaultFilterMode = 'all',
  height = 520,
  rowHeight = 34,
  chunkSize,
  messages,
  adapter,
  renderHeader,
  renderToolbarActions,
  renderFooterActions,
  renderEmptyState,
  unstyled,
  classNames,
  styles,
  theme,
}: SheetExcelEditorProps<TColumns>) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles, theme };
  const lastInitialFileRef = useRef<File | null>(null);

  const {
    status,
    progress,
    result,
    error,
    revision,
    canUndo,
    canRedo,
    editHistory,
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
  } = useSheetValidator(schema, { chunkSize, messages, adapter });

  useEffect(() => {
    if (initialFile && initialFile !== lastInitialFileRef.current) {
      lastInitialFileRef.current = initialFile;
      void validateFile(initialFile);
    }
    return () => {
      // Allow React StrictMode's simulated unmount/remount to re-trigger validation.
      lastInitialFileRef.current = null;
    };
  }, [initialFile, validateFile]);

  const editorCtx: SheetExcelEditorContext<TColumns> = {
    status,
    result,
    revision,
    canUndo,
    canRedo,
    editHistory,
    validateFile: (input) => validateFile(input),
    patchCell: (r, c, v) => {
      patchCell(r, c, v);
    },
    deleteRows,
    undo: () => {
      undo();
    },
    redo: () => {
      redo();
    },
    reset,
    downloadTemplate: () => downloadTemplate(),
    downloadErrorReport: () => downloadErrorReport(),
    downloadCleanWorkbook: () => downloadCleanWorkbook(),
  };

  const handlePrimarySubmit = async () => {
    if (!result) return;
    if (onAttachCleanFile) {
      const { exportCleanWorkbook } = await import('../exporter/exportCleanWorkbook.js');
      const useCsv = result.validRowCount > 50_000;
      const format = useCsv ? 'csv' : 'xlsx';
      const bytes = await exportCleanWorkbook(result, {
        format,
        onlyValid: true,
        headerStyle: 'key',
      });
      const mime =
        format === 'csv'
          ? 'text/csv;charset=utf-8'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
      const file = new File([new Uint8Array(bytes)], `${schema.id}_validated.${format}`, {
        type: mime,
        lastModified: Date.now(),
      });
      await onAttachCleanFile({ file, result });
    }
    if (onComplete) {
      await onComplete(result.toTypedRows({ onlyValid: true }));
    }
  };

  const canSubmit =
    result !== null &&
    result.headers.missingRequired.length === 0 &&
    result.datasetErrors.length === 0 &&
    (allowPartialSubmit ? result.validRowCount > 0 : result.isValid);

  return (
    <section {...slotProps('root', 'sg-root', styling)} data-sg-theme={theme}>
      {renderHeader ? (
        renderHeader(editorCtx)
      ) : (
        <header {...slotProps('header', 'sg-header', styling)}>
          <div>
            <h2 {...slotProps('title', 'sg-title', styling)}>{title ?? schema.title}</h2>
            {subtitle && (
              <p {...slotProps('subtitle', 'sg-subtitle', styling)}>{subtitle}</p>
            )}
          </div>

          <div className={!unstyled ? 'sg-actions' : undefined}>
            {result && (
              <span
                {...slotProps(
                  'badge',
                  result.isValid ? 'sg-badge sg-badge-ok' : 'sg-badge sg-badge-err',
                  styling,
                )}
              >
                {result.isValid
                  ? `${numberFmt.format(result.validRowCount)} valid rows`
                  : `${numberFmt.format(result.errorCellCount)} errors in ${numberFmt.format(result.invalidRowCount)} rows`}
              </span>
            )}

            {result && (
              <button
                type="button"
                {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
                onClick={reset}
              >
                Upload Another File
              </button>
            )}

            {onCancel && (
              <button
                type="button"
                {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
                onClick={onCancel}
              >
                Cancel
              </button>
            )}
          </div>
        </header>
      )}

      {error && (
        <div role="alert" {...slotProps('errorBanner', 'sg-error-banner', styling)}>
          {error.message}
        </div>
      )}

      {status === 'idle' &&
        (renderEmptyState ? (
          renderEmptyState(editorCtx)
        ) : (
          <SheetDropzone
            onFileSelect={(file) => void validateFile(file)}
            onDownloadTemplate={
              showTemplateDownload
                ? () => void (onDownloadTemplate ? onDownloadTemplate() : downloadTemplate())
                : undefined
            }
            {...styling}
          />
        ))}

      {(status === 'parsing' || status === 'validating') && (
        <div className={!unstyled ? 'sg-progress-wrap' : undefined}>
          <div className={!unstyled ? 'sg-progress-meta' : undefined}>
            <span>
              {status === 'parsing'
                ? 'Reading spreadsheet...'
                : `Validating rows (${numberFmt.format(progress.processedRows)} / ${numberFmt.format(progress.totalRows)})`}
            </span>
            <span>{progress.percent}%</span>
          </div>
          <div {...slotProps('progressTrack', 'sg-progress-track', styling)}>
            <div
              {...slotProps('progressFill', 'sg-progress-fill', styling)}
              style={{ ...styles?.progressFill, width: `${progress.percent}%` }}
            />
          </div>
          <div>
            <button
              type="button"
              {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
              onClick={cancel}
            >
              Cancel
            </button>
          </div>
        </div>
      )}

      {status === 'ready' && result && (
        <>
          {result.datasetErrors.length > 0 && (
            <div role="alert" {...slotProps('errorBanner', 'sg-error-banner', styling)}>
              {result.datasetErrors.map((d) => d.message).join(' • ')}
            </div>
          )}

          {result.headers.missingRequired.length > 0 && (
            <ColumnMapper
              schema={schema}
              diagnostics={result.headers}
              onApplyMapping={(mapping) => void patchColumnMapping(mapping)}
              {...styling}
            />
          )}

          <SheetGrid
            result={result}
            revision={revision}
            onPatchCell={(r, c, v) => {
              patchCell(r, c, v);
            }}
            onDeleteRows={
              readOnly
                ? undefined
                : (rows) => {
                    void deleteRows(rows);
                  }
            }
            canUndo={canUndo}
            canRedo={canRedo}
            onUndo={readOnly ? undefined : undo}
            onRedo={readOnly ? undefined : redo}
            editHistory={readOnly ? undefined : editHistory}
            onRevertEdit={
              readOnly
                ? undefined
                : (id) => {
                    revertEdit(id);
                  }
            }
            showStatusColumn={showStatusColumn}
            showTypeBadges={showTypeBadges}
            readOnly={readOnly}
            defaultFilterMode={defaultFilterMode}
            height={height}
            rowHeight={rowHeight}
            toolbarActions={renderToolbarActions?.(editorCtx)}
            {...styling}
          />

          {renderFooterActions ? (
            renderFooterActions(editorCtx)
          ) : (
            <div
              className={!unstyled ? 'sg-actions' : undefined}
              style={!unstyled ? { justifyContent: 'flex-end' } : undefined}
            >
              {result.invalidRowCount > 0 && (
                <button
                  type="button"
                  {...slotProps('dangerButton', 'sg-btn sg-btn-danger', styling)}
                  onClick={() => void downloadErrorReport()}
                >
                  Download Error Report (.xlsx)
                </button>
              )}

              <button
                type="button"
                disabled={result.validRowCount === 0}
                {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
                onClick={() => void downloadCleanWorkbook()}
              >
                Export Clean (.xlsx)
              </button>

              {(onComplete || onAttachCleanFile) && (
                <button
                  type="button"
                  disabled={!canSubmit}
                  {...slotProps('primaryButton', 'sg-btn sg-btn-primary', styling)}
                  onClick={() => void handlePrimarySubmit()}
                >
                  {submitLabel} ({numberFmt.format(result.validRowCount)})
                </button>
              )}
            </div>
          )}
        </>
      )}
    </section>
  );
}
