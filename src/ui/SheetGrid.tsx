/**
 * High-scale paginated editable spreadsheet grid (`SheetGrid`).
 *
 * Slices only the active page of row indices from `result.matrix` so 100k–500k
 * row imports stay responsive. Clicking any cell opens an inline editor wired
 * directly to `result.patchCell()` for O(1) incremental re-validation.
 */

import { useMemo, useState } from 'react';
import type { ColumnRecord } from '../core/schema/defineSheetSchema.js';
import type { ValidationResult } from '../core/validator/validateWorkbook.js';
import type { CellEditEntry } from '../react/useSheetValidator.js';
import { EditHistoryDrawer } from './EditHistoryDrawer.js';
import { SheetSelect } from './SheetSelect.js';
import { cx, slotProps, type SheetGuardStylingProps } from './types.js';

export type GridFilterMode = 'all' | 'errors';

export interface SheetGridProps<TColumns extends ColumnRecord> extends SheetGuardStylingProps {
  result: ValidationResult<TColumns>;
  /** Revision counter bumped on in-place cell edits so the grid re-renders cleanly. */
  revision: number;
  onPatchCell: (rowIndex: number, colIndex: number, newValue: string) => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onUndo?: () => void;
  onRedo?: () => void;
  /** Session edit history rendered in a compact pill + slide-over drawer before Undo. */
  editHistory?: readonly CellEditEntry[];
  onRevertEdit?: (editId: string) => void;
  defaultPageSize?: number;
}

const numberFmt = new Intl.NumberFormat();

/**
 * Generates compact sliding-window page numbers with ellipsis markers
 * (e.g. `[1, '…', 4, 5, 6, 7, 8, '…', 1000]`).
 */
function buildPageWindow(currentPage: number, totalPages: number): Array<number | 'ellipsis'> {
  if (totalPages <= 7) {
    return Array.from({ length: totalPages }, (_, i) => i + 1);
  }

  const pages: Array<number | 'ellipsis'> = [1];
  const start = Math.max(2, currentPage - 1);
  const end = Math.min(totalPages - 1, currentPage + 1);

  if (start > 2) pages.push('ellipsis');
  for (let p = start; p <= end; p++) pages.push(p);
  if (end < totalPages - 1) pages.push('ellipsis');
  pages.push(totalPages);

  return pages;
}

export function SheetGrid<TColumns extends ColumnRecord>({
  result,
  revision,
  onPatchCell,
  canUndo = false,
  canRedo = false,
  onUndo,
  onRedo,
  editHistory,
  onRevertEdit,
  defaultPageSize = 25,
  unstyled,
  classNames,
  styles,
  theme,
}: SheetGridProps<TColumns>) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles, theme };
  const [historyOpen, setHistoryOpen] = useState(false);

  const [filterMode, setFilterMode] = useState<GridFilterMode>(
    result.invalidRowCount > 0 ? 'errors' : 'all',
  );
  const [searchQuery, setSearchQuery] = useState('');
  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(defaultPageSize);
  const [jumpInput, setJumpInput] = useState('');
  const [selected, setSelected] = useState<{ rowIndex: number; colIndex: number } | null>(null);
  const [editing, setEditing] = useState<{ rowIndex: number; colIndex: number; draft: string } | null>(
    null,
  );
  const [findOpen, setFindOpen] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [errorCursor, setErrorCursor] = useState(0);

  // Filter row indices without cloning `result.matrix`.
  const filteredRowIndices = useMemo(() => {
    void revision;
    const baseIndices =
      filterMode === 'errors'
        ? result.invalidRowIndices
        : Array.from({ length: result.totalRows }, (_, i) => i);

    const q = searchQuery.trim().toLowerCase();
    if (q.length === 0) {
      return baseIndices;
    }

    const matched: number[] = [];
    for (let i = 0; i < baseIndices.length; i++) {
      const rowIdx = baseIndices[i]!;
      const row = result.matrix[rowIdx];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        if ((row[c] ?? '').toLowerCase().includes(q)) {
          matched.push(rowIdx);
          break;
        }
      }
    }
    return matched;
  }, [result, revision, filterMode, searchQuery]);

  const totalFiltered = filteredRowIndices.length;
  const totalPages = Math.max(1, Math.ceil(totalFiltered / pageSize));
  const safePage = Math.min(page, totalPages);
  const pageStart = (safePage - 1) * pageSize;
  const visibleRowIndices = filteredRowIndices.slice(pageStart, pageStart + pageSize);
  const pageWindow = buildPageWindow(safePage, totalPages);

  const commitEdit = () => {
    if (!editing) return;
    onPatchCell(editing.rowIndex, editing.colIndex, editing.draft);
    setEditing(null);
  };

  const handleJumpNextError = () => {
    const invalidRows = result.invalidRowIndices;
    if (invalidRows.length === 0) return;
    const targetRowIdx = invalidRows[errorCursor % invalidRows.length]!;
    setErrorCursor((c) => c + 1);
    const rowErrs = result.errors.get(targetRowIdx);
    const firstErrCol = rowErrs ? Number(Object.keys(rowErrs)[0] ?? 0) : 0;

    // Locate the target row in the active filtered list and jump directly to its page.
    const pos = filteredRowIndices.indexOf(targetRowIdx);
    if (pos !== -1) {
      setPage(Math.floor(pos / pageSize) + 1);
    } else {
      setFilterMode('errors');
      setSearchQuery('');
      const errPos = invalidRows.indexOf(targetRowIdx);
      setPage(Math.floor(Math.max(0, errPos) / pageSize) + 1);
    }
    setSelected({ rowIndex: targetRowIdx, colIndex: firstErrCol });
  };

  const handleReplaceAll = () => {
    const needle = findText;
    if (!needle) return;
    for (let i = 0; i < filteredRowIndices.length; i++) {
      const rIdx = filteredRowIndices[i]!;
      const row = result.matrix[rIdx];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const cellVal = row[c] ?? '';
        if (cellVal === needle) {
          onPatchCell(rIdx, c, replaceText);
        }
      }
    }
  };

  const headers = result.headers.rawHeaders;
  const pageSizeOptions = [25, 50, 100, 250].map((size) => ({
    value: String(size),
    label: `${size} / page`,
  }));

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 12 }}>
      <div {...slotProps('toolbar', 'sg-toolbar', styling)}>
        <div {...slotProps('filterGroup', 'sg-filter-group', styling)}>
          <button
            type="button"
            {...slotProps(
              'filterButton',
              'sg-filter-btn',
              styling,
              cx(
                filterMode === 'all' && !unstyled && 'sg-filter-btn-active',
                filterMode === 'all' && classNames?.filterButtonActive,
              ),
            )}
            onClick={() => {
              setFilterMode('all');
              setPage(1);
            }}
          >
            All Rows ({numberFmt.format(result.totalRows)})
          </button>
          <button
            type="button"
            {...slotProps(
              'filterButton',
              'sg-filter-btn',
              styling,
              cx(
                filterMode === 'errors' && !unstyled && 'sg-filter-btn-active',
                filterMode === 'errors' && classNames?.filterButtonActive,
              ),
            )}
            onClick={() => {
              setFilterMode('errors');
              setPage(1);
            }}
          >
            Errors Only ({numberFmt.format(result.invalidRowCount)})
          </button>
        </div>

        <div className={!unstyled ? 'sg-actions' : undefined}>
          <input
            type="search"
            placeholder="Search rows..."
            value={searchQuery}
            {...slotProps('searchInput', 'sg-input', styling)}
            onChange={(e) => {
              setSearchQuery(e.target.value);
              setPage(1);
            }}
          />

          {result.invalidRowCount > 0 && (
            <button
              type="button"
              {...slotProps('dangerButton', 'sg-btn sg-btn-danger sg-btn-sm', styling)}
              onClick={handleJumpNextError}
              title="Jump to next validation error"
            >
              Next Error
            </button>
          )}

          <button
            type="button"
            {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary sg-btn-sm', styling)}
            onClick={() => setFindOpen((v) => !v)}
            title="Find and replace across visible rows"
          >
            Find &amp; Replace
          </button>

          {editHistory !== undefined && (
            <button
              type="button"
              className={!unstyled ? 'sg-history-pill' : undefined}
              onClick={() => setHistoryOpen(true)}
              title="View inline edit history"
            >
              <span>Edits</span>
              <span className={!unstyled ? 'sg-history-pill-count' : undefined}>
                {numberFmt.format(editHistory.length)}
              </span>
            </button>
          )}

          {onUndo && (
            <button
              type="button"
              disabled={!canUndo}
              {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
              onClick={onUndo}
            >
              Undo
            </button>
          )}

          {onRedo && (
            <button
              type="button"
              disabled={!canRedo}
              {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary', styling)}
              onClick={onRedo}
            >
              Redo
            </button>
          )}
        </div>
      </div>

      {findOpen && (
        <div className={!unstyled ? 'sg-find-bar' : undefined}>
          <input
            type="text"
            placeholder="Find exact value..."
            value={findText}
            className={!unstyled ? 'sg-input' : undefined}
            onChange={(e) => setFindText(e.target.value)}
          />
          <input
            type="text"
            placeholder="Replace with..."
            value={replaceText}
            className={!unstyled ? 'sg-input' : undefined}
            onChange={(e) => setReplaceText(e.target.value)}
          />
          <button
            type="button"
            disabled={findText.length === 0}
            {...slotProps('primaryButton', 'sg-btn sg-btn-primary sg-btn-sm', styling)}
            onClick={handleReplaceAll}
          >
            Replace All
          </button>
          <button
            type="button"
            className={!unstyled ? 'sg-icon-btn' : undefined}
            aria-label="Close find and replace"
            onClick={() => setFindOpen(false)}
          >
            ✕
          </button>
        </div>
      )}

      <div {...slotProps('tableWrap', 'sg-table-wrap', styling)}>
        <table {...slotProps('table', 'sg-table', styling)}>
          <thead {...slotProps('thead', 'sg-thead', styling)}>
            <tr>
              <th {...slotProps('th', 'sg-th', styling)}>#</th>
              {headers.map((rawHeader, colIdx) => {
                const colKey = result.headers.indexToColumnKey.get(colIdx);
                const colDef = colKey ? result.schema.columns[colKey] : undefined;
                const display = colDef?.config.label ?? (rawHeader || `Col ${colIdx + 1}`);
                return (
                  <th key={colIdx} {...slotProps('th', 'sg-th', styling)}>
                    {display}
                    {colDef?.config.required ? ' *' : ''}
                  </th>
                );
              })}
            </tr>
          </thead>

          <tbody>
            {visibleRowIndices.length === 0 ? (
              <tr>
                <td
                  colSpan={headers.length + 1}
                  style={{ padding: 24, textAlign: 'center', opacity: 0.7 }}
                >
                  {filterMode === 'errors'
                    ? 'No validation errors found.'
                    : 'No rows match your filter.'}
                </td>
              </tr>
            ) : (
              visibleRowIndices.map((rowIndex) => {
                const row = result.matrix[rowIndex] ?? [];
                const rowErrors = result.errors.get(rowIndex);

                return (
                  <tr key={rowIndex} {...slotProps('tr', 'sg-tr', styling)}>
                    <td
                      className={!unstyled ? 'sg-td sg-td-rownum' : undefined}
                      title={`Excel row ${rowIndex + 2}`}
                    >
                      {rowIndex + 2}
                    </td>

                    {headers.map((_, colIdx) => {
                      const cellErr = rowErrors?.[colIdx];
                      const isSelected =
                        selected?.rowIndex === rowIndex && selected?.colIndex === colIdx;
                      const isEditing =
                        editing?.rowIndex === rowIndex && editing?.colIndex === colIdx;
                      const value = row[colIdx] ?? '';
                      const colKey = result.headers.indexToColumnKey.get(colIdx);
                      const colMeta = colKey ? result.schema.columns[colKey]?.config : undefined;
                      const enumValues =
                        colMeta?.kind === 'enum' && colMeta.values ? colMeta.values : undefined;

                      return (
                        <td
                          key={colIdx}
                          {...slotProps(
                            'td',
                            'sg-td',
                            styling,
                            cx(
                              cellErr && !unstyled && 'sg-cell-error',
                              cellErr && classNames?.errorCell,
                              isSelected && !isEditing && !unstyled && 'sg-cell-selected',
                            ),
                          )}
                          data-invalid={cellErr ? 'true' : 'false'}
                          title={cellErr ? `[${cellErr.code}] ${cellErr.message}` : value}
                          onClick={() => {
                            setSelected({ rowIndex, colIndex: colIdx });
                            if (!isEditing) {
                              setEditing({ rowIndex, colIndex: colIdx, draft: value });
                            }
                          }}
                        >
                          {isEditing ? (
                            enumValues ? (
                              <SheetSelect
                                compact
                                value={editing.draft}
                                options={enumValues.map((v) => ({ value: v, label: v }))}
                                placeholder="Select value..."
                                searchable={enumValues.length > 6}
                                unstyled={unstyled}
                                onChange={(nextVal) => {
                                  onPatchCell(rowIndex, colIdx, nextVal);
                                  setEditing(null);
                                }}
                              />
                            ) : (
                              <input
                                autoFocus
                                value={editing.draft}
                                {...slotProps('cellInput', 'sg-cell-input', styling)}
                                onChange={(e) =>
                                  setEditing({ ...editing, draft: e.target.value })
                                }
                                onBlur={commitEdit}
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') {
                                    e.preventDefault();
                                    commitEdit();
                                  } else if (e.key === 'Escape') {
                                    e.preventDefault();
                                    setEditing(null);
                                  }
                                }}
                              />
                            )
                          ) : (
                            value
                          )}
                        </td>
                      );
                    })}
                  </tr>
                );
              })
            )}
          </tbody>
        </table>
      </div>

      <div {...slotProps('pagination', 'sg-pagination', styling)}>
        <span>
          Showing {totalFiltered === 0 ? 0 : numberFmt.format(pageStart + 1)}–
          {numberFmt.format(Math.min(pageStart + pageSize, totalFiltered))} of{' '}
          {numberFmt.format(totalFiltered)} rows
        </span>

        <div className={!unstyled ? 'sg-page-controls' : undefined}>
          <div style={{ width: 112 }}>
            <SheetSelect
              compact
              searchable={false}
              ariaLabel="Rows per page"
              value={String(pageSize)}
              options={pageSizeOptions}
              unstyled={unstyled}
              onChange={(val) => {
                setPageSize(Number(val));
                setPage(1);
              }}
            />
          </div>

          <button
            type="button"
            disabled={safePage <= 1}
            className={!unstyled ? 'sg-page-btn' : undefined}
            onClick={() => setPage(1)}
            aria-label="First page"
          >
            «
          </button>
          <button
            type="button"
            disabled={safePage <= 1}
            className={!unstyled ? 'sg-page-btn' : undefined}
            onClick={() => setPage((p) => Math.max(1, p - 1))}
            aria-label="Previous page"
          >
            ‹
          </button>

          {pageWindow.map((item, idx) =>
            item === 'ellipsis' ? (
              <span key={`e-${idx}`} style={{ padding: '0 4px' }}>
                …
              </span>
            ) : (
              <button
                key={item}
                type="button"
                className={
                  !unstyled
                    ? cx('sg-page-btn', item === safePage && 'sg-page-btn-active')
                    : undefined
                }
                onClick={() => setPage(item)}
              >
                {numberFmt.format(item)}
              </button>
            ),
          )}

          <button
            type="button"
            disabled={safePage >= totalPages}
            className={!unstyled ? 'sg-page-btn' : undefined}
            onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
            aria-label="Next page"
          >
            ›
          </button>
          <button
            type="button"
            disabled={safePage >= totalPages}
            className={!unstyled ? 'sg-page-btn' : undefined}
            onClick={() => setPage(totalPages)}
            aria-label="Last page"
          >
            »
          </button>

          {totalPages > 7 && (
            <form
              style={{ display: 'inline-flex', alignItems: 'center', gap: 4, marginLeft: 4 }}
              onSubmit={(e) => {
                e.preventDefault();
                const parsed = Number.parseInt(jumpInput, 10);
                if (Number.isFinite(parsed) && parsed >= 1 && parsed <= totalPages) {
                  setPage(parsed);
                  setJumpInput('');
                }
              }}
            >
              <input
                type="number"
                min={1}
                max={totalPages}
                placeholder="Page"
                value={jumpInput}
                className={!unstyled ? 'sg-input' : undefined}
                style={{ width: 72, padding: '4px 6px' }}
                onChange={(e) => setJumpInput(e.target.value)}
              />
            </form>
          )}
        </div>
      </div>
      {editHistory !== undefined && (
        <EditHistoryDrawer
          open={historyOpen}
          onClose={() => setHistoryOpen(false)}
          entries={editHistory}
          onRevertEdit={onRevertEdit}
          onUndoLast={canUndo ? onUndo : undefined}
          {...styling}
        />
      )}
    </div>
  );
}
