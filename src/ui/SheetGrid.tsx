/**
 * High-scale paginated editable spreadsheet grid (`SheetGrid`).
 *
 * Slices only the active page of row indices from `result.matrix` so 100k–500k
 * row imports stay responsive. Clicking any cell opens an inline editor wired
 * directly to `result.patchCell()` for O(1) incremental re-validation.
 */

import { useEffect, useMemo, useRef, useState } from 'react';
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
  /** Optional bulk row deletion handler; enables row checkboxes and Delete Rows action. */
  onDeleteRows?: (rowIndices: number[]) => void;
  canUndo?: boolean;
  canRedo?: boolean;
  onUndo?: () => void;
  onRedo?: () => void;
  /** Session edit history rendered in a compact pill + slide-over drawer before Undo. */
  editHistory?: readonly CellEditEntry[];
  onRevertEdit?: (editId: string) => void;
  defaultPageSize?: number;
}

interface CellRange {
  anchorVisPos: number;
  anchorCol: number;
  focusVisPos: number;
  focusCol: number;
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
  onDeleteRows,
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
  const [cellRange, setCellRange] = useState<CellRange | null>(null);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(() => new Set());
  const [editing, setEditing] = useState<{ rowIndex: number; colIndex: number; draft: string } | null>(
    null,
  );
  const [findOpen, setFindOpen] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [errorCursor, setErrorCursor] = useState(0);

  // Drag states for rectangular cell selection and Excel-style fill-handle drag-down.
  const isSelectingRangeRef = useRef(false);
  const [fillPreviewEndVisPos, setFillPreviewEndVisPos] = useState<number | null>(null);
  const isFillingRef = useRef(false);
  const lastCheckedVisPosRef = useRef<number | null>(null);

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

  // Normalized rectangular bounds for active multi-cell range selection.
  const normalizedRange = useMemo(() => {
    if (!cellRange) return null;
    return {
      minRow: Math.min(cellRange.anchorVisPos, cellRange.focusVisPos),
      maxRow: Math.max(cellRange.anchorVisPos, cellRange.focusVisPos),
      minCol: Math.min(cellRange.anchorCol, cellRange.focusCol),
      maxCol: Math.max(cellRange.anchorCol, cellRange.focusCol),
    };
  }, [cellRange]);

  const selectedCellCount = normalizedRange
    ? (normalizedRange.maxRow - normalizedRange.minRow + 1) *
      (normalizedRange.maxCol - normalizedRange.minCol + 1)
    : 0;

  const clearSelectedRange = () => {
    if (!normalizedRange) return;
    for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
      const rowIndex = visibleRowIndices[visPos];
      if (rowIndex === undefined) continue;
      for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
        onPatchCell(rowIndex, colIdx, '');
      }
    }
  };

  // Global mouseup handler commits range selection or Excel fill-handle drag-down.
  useEffect(() => {
    const handleMouseUp = () => {
      if (isSelectingRangeRef.current) {
        isSelectingRangeRef.current = false;
      }

      if (isFillingRef.current && normalizedRange && fillPreviewEndVisPos !== null) {
        const srcHeight = normalizedRange.maxRow - normalizedRange.minRow + 1;
        for (let targetVis = normalizedRange.maxRow + 1; targetVis <= fillPreviewEndVisPos; targetVis++) {
          const targetRowIdx = visibleRowIndices[targetVis];
          if (targetRowIdx === undefined) continue;
          const offset = (targetVis - (normalizedRange.maxRow + 1)) % srcHeight;
          const srcRowIdx = visibleRowIndices[normalizedRange.minRow + offset];
          if (srcRowIdx === undefined) continue;

          for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
            const srcVal = result.matrix[srcRowIdx]?.[colIdx] ?? '';
            onPatchCell(targetRowIdx, colIdx, srcVal);
          }
        }

        // Extend active selection to include the newly filled cells just like Excel.
        setCellRange({
          anchorVisPos: normalizedRange.minRow,
          anchorCol: normalizedRange.minCol,
          focusVisPos: fillPreviewEndVisPos,
          focusCol: normalizedRange.maxCol,
        });
      }

      isFillingRef.current = false;
      setFillPreviewEndVisPos(null);
    };

    window.addEventListener('mouseup', handleMouseUp);
    return () => window.removeEventListener('mouseup', handleMouseUp);
  }, [normalizedRange, fillPreviewEndVisPos, visibleRowIndices, result.matrix, onPatchCell]);

  const toggleRowSelection = (rowIndex: number, visPos: number, shiftKey: boolean) => {
    setSelectedRows((prev) => {
      const next = new Set(prev);
      if (shiftKey && lastCheckedVisPosRef.current !== null) {
        const start = Math.min(lastCheckedVisPosRef.current, visPos);
        const end = Math.max(lastCheckedVisPosRef.current, visPos);
        for (let i = start; i <= end; i++) {
          const rIdx = visibleRowIndices[i];
          if (rIdx !== undefined) next.add(rIdx);
        }
      } else if (next.has(rowIndex)) {
        next.delete(rowIndex);
      } else {
        next.add(rowIndex);
      }
      return next;
    });
    lastCheckedVisPosRef.current = visPos;
  };

  const allVisibleSelected =
    visibleRowIndices.length > 0 && visibleRowIndices.every((rIdx) => selectedRows.has(rIdx));

  const toggleAllVisibleRows = () => {
    setSelectedRows((prev) => {
      const next = new Set(prev);
      if (allVisibleSelected) {
        for (const rIdx of visibleRowIndices) next.delete(rIdx);
      } else {
        for (const rIdx of visibleRowIndices) next.add(rIdx);
      }
      return next;
    });
  };

  const handleDeleteSelectedRows = () => {
    if (!onDeleteRows || selectedRows.size === 0) return;
    onDeleteRows(Array.from(selectedRows));
    setSelectedRows(new Set());
    setCellRange(null);
    setSelected(null);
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

          {onDeleteRows && selectedRows.size > 0 && (
            <button
              type="button"
              {...slotProps('dangerButton', 'sg-btn sg-btn-danger sg-btn-sm', styling)}
              onClick={handleDeleteSelectedRows}
            >
              Delete Rows ({numberFmt.format(selectedRows.size)})
            </button>
          )}

          {selectedCellCount > 1 && (
            <button
              type="button"
              {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary sg-btn-sm', styling)}
              onClick={clearSelectedRange}
              title="Clear values in selected cells (Delete)"
            >
              Clear ({numberFmt.format(selectedCellCount)} cells)
            </button>
          )}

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

      <div
        {...slotProps('tableWrap', 'sg-table-wrap', styling)}
        tabIndex={0}
        onKeyDown={(e) => {
          if (editing) return;
          if ((e.key === 'Delete' || e.key === 'Backspace') && normalizedRange) {
            e.preventDefault();
            clearSelectedRange();
          }
        }}
      >
        <table {...slotProps('table', 'sg-table', styling)}>
          <thead {...slotProps('thead', 'sg-thead', styling)}>
            <tr>
              {onDeleteRows && (
                <th className={!unstyled ? 'sg-th sg-checkbox-col' : undefined}>
                  <input
                    type="checkbox"
                    aria-label="Select all rows on page"
                    className={!unstyled ? 'sg-checkbox' : undefined}
                    checked={allVisibleSelected}
                    onChange={toggleAllVisibleRows}
                  />
                </th>
              )}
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
                  colSpan={headers.length + (onDeleteRows ? 2 : 1)}
                  style={{ padding: 24, textAlign: 'center', opacity: 0.7 }}
                >
                  {filterMode === 'errors'
                    ? 'No validation errors found.'
                    : 'No rows match your filter.'}
                </td>
              </tr>
            ) : (
              visibleRowIndices.map((rowIndex, visPos) => {
                const row = result.matrix[rowIndex] ?? [];
                const rowErrors = result.errors.get(rowIndex);
                const isRowChecked = selectedRows.has(rowIndex);

                return (
                  <tr
                    key={rowIndex}
                    {...slotProps(
                      'tr',
                      'sg-tr',
                      styling,
                      cx(isRowChecked && !unstyled && 'sg-tr-selected'),
                    )}
                  >
                    {onDeleteRows && (
                      <td className={!unstyled ? 'sg-td sg-checkbox-col' : undefined}>
                        <input
                          type="checkbox"
                          aria-label={`Select row ${rowIndex + 2}`}
                          className={!unstyled ? 'sg-checkbox' : undefined}
                          checked={isRowChecked}
                          onChange={() => undefined}
                          onClick={(e) => {
                            e.stopPropagation();
                            toggleRowSelection(rowIndex, visPos, e.shiftKey);
                          }}
                        />
                      </td>
                    )}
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
                      const isInRange =
                        normalizedRange !== null &&
                        visPos >= normalizedRange.minRow &&
                        visPos <= normalizedRange.maxRow &&
                        colIdx >= normalizedRange.minCol &&
                        colIdx <= normalizedRange.maxCol;
                      const isFillPreview =
                        normalizedRange !== null &&
                        fillPreviewEndVisPos !== null &&
                        visPos > normalizedRange.maxRow &&
                        visPos <= fillPreviewEndVisPos &&
                        colIdx >= normalizedRange.minCol &&
                        colIdx <= normalizedRange.maxCol;
                      const isFillHandleCorner =
                        normalizedRange !== null &&
                        visPos === normalizedRange.maxRow &&
                        colIdx === normalizedRange.maxCol;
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
                              isInRange && !isSelected && !unstyled && 'sg-cell-in-range',
                              isFillPreview && !unstyled && 'sg-cell-fill-preview',
                              isSelected && !isEditing && !unstyled && 'sg-cell-selected',
                            ),
                          )}
                          data-invalid={cellErr ? 'true' : 'false'}
                          title={cellErr ? `[${cellErr.code}] ${cellErr.message}` : value}
                          onMouseDown={(e) => {
                            if (e.button !== 0 || isEditing) return;
                            setSelected({ rowIndex, colIndex: colIdx });
                            if (e.shiftKey && cellRange) {
                              setCellRange({
                                ...cellRange,
                                focusVisPos: visPos,
                                focusCol: colIdx,
                              });
                            } else {
                              isSelectingRangeRef.current = true;
                              setCellRange({
                                anchorVisPos: visPos,
                                anchorCol: colIdx,
                                focusVisPos: visPos,
                                focusCol: colIdx,
                              });
                            }
                          }}
                          onMouseEnter={() => {
                            if (isSelectingRangeRef.current) {
                              setCellRange((prev) =>
                                prev
                                  ? { ...prev, focusVisPos: visPos, focusCol: colIdx }
                                  : prev,
                              );
                            } else if (isFillingRef.current && normalizedRange) {
                              setFillPreviewEndVisPos(
                                visPos > normalizedRange.maxRow ? visPos : null,
                              );
                            }
                          }}
                          onDoubleClick={() => {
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
                            <>
                              {value}
                              {isFillHandleCorner && !unstyled && (
                                <span
                                  className="sg-fill-handle"
                                  title="Drag down to fill cells"
                                  onMouseDown={(e) => {
                                    e.stopPropagation();
                                    e.preventDefault();
                                    isFillingRef.current = true;
                                  }}
                                />
                              )}
                            </>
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
