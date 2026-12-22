/**
 * All-in-one drop-in spreadsheet import, validation, repair, and export workbench
 * (`<SheetGuardWorkbench />`).
 *
 * Composes `useSheetValidator`, `SheetDropzone`, live progress bar, `ColumnMapper`,
 * and `SheetGrid` with full style customization via CSS variables, `classNames`
 * slots, `styles` slots, or `unstyled` mode.
 */

import type {
  ColumnRecord,
  InferColumns,
  SheetSchema,
} from '../core/schema/defineSheetSchema.js';
import type { ErrorMessageCatalog, WorkbookAdapter } from '../core/types.js';
import { useSheetValidator } from '../react/useSheetValidator.js';
import { ColumnMapper } from './ColumnMapper.js';
import { SheetDropzone } from './SheetDropzone.js';
import { SheetGrid } from './SheetGrid.js';
import { slotProps, type SheetGuardStylingProps } from './types.js';

export interface SheetGuardWorkbenchProps<TColumns extends ColumnRecord>
  extends SheetGuardStylingProps {
  schema: SheetSchema<TColumns>;
  /** Custom heading (defaults to `schema.title`). */
  title?: string;
  /** Optional subtitle displayed below the heading. */
  subtitle?: string;
  /** Invoked when the user clicks the submit CTA with clean typed rows. */
  onComplete?: (rows: InferColumns<TColumns>[]) => void | Promise<void>;
  /** Label for the primary submit button (default: `'Import Valid Rows'`). */
  submitLabel?: string;
  /** Allow submitting valid rows even when some rows still have errors (default: false). */
  allowPartialSubmit?: boolean;
  /** Show the Download Template button (default: true). */
  showTemplateDownload?: boolean;
  /** Rows processed per validation chunk (default: 10,000). */
  chunkSize?: number;
  /** Custom or localized error messages. */
  messages?: ErrorMessageCatalog;
  /** Custom WorkbookAdapter override. */
  adapter?: WorkbookAdapter;
}

const numberFmt = new Intl.NumberFormat();

export function SheetGuardWorkbench<TColumns extends ColumnRecord>({
  schema,
  title,
  subtitle,
  onComplete,
  submitLabel = 'Import Valid Rows',
  allowPartialSubmit = false,
  showTemplateDownload = true,
  chunkSize,
  messages,
  adapter,
  unstyled,
  classNames,
  styles,
  theme,
}: SheetGuardWorkbenchProps<TColumns>) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles, theme };

  const {
    status,
    progress,
    result,
    error,
    revision,
    canUndo,
    canRedo,
    validateFile,
    patchCell,
    patchColumnMapping,
    undo,
    redo,
    downloadTemplate,
    downloadErrorReport,
    downloadCleanWorkbook,
    cancel,
    reset,
  } = useSheetValidator(schema, { chunkSize, messages, adapter });

  const canSubmit =
    result !== null &&
    result.headers.missingRequired.length === 0 &&
    result.datasetErrors.length === 0 &&
    (allowPartialSubmit ? result.validRowCount > 0 : result.isValid);

  return (
    <section
      {...slotProps('root', 'sg-root', styling)}
      data-sg-theme={theme}
    >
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
        </div>
      </header>

      {error && (
        <div role="alert" {...slotProps('errorBanner', 'sg-error-banner', styling)}>
          {error.message}
        </div>
      )}

      {status === 'idle' && (
        <SheetDropzone
          onFileSelect={(file) => void validateFile(file)}
          onDownloadTemplate={showTemplateDownload ? () => void downloadTemplate() : undefined}
          {...styling}
        />
      )}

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
            canUndo={canUndo}
            canRedo={canRedo}
            onUndo={undo}
            onRedo={redo}
            {...styling}
          />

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

            {onComplete && (
              <button
                type="button"
                disabled={!canSubmit}
                {...slotProps('primaryButton', 'sg-btn sg-btn-primary', styling)}
                onClick={() => void onComplete(result.toTypedRows({ onlyValid: true }))}
              >
                {submitLabel} ({numberFmt.format(result.validRowCount)})
              </button>
            )}
          </div>
        </>
      )}
    </section>
  );
}
