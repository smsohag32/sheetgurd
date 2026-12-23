/**
 * High-scale, Microsoft Excel-grade virtualized spreadsheet editor (`SheetGrid`).
 *
 * Uses zero-dependency browser-safe virtual scrolling (`MAX_VIRTUAL_SCROLL_HEIGHT = 10M px`)
 * so spreadsheets with 100k–1M+ rows scroll smoothly at 60 FPS with only ~35 DOM rows
 * mounted at any moment — no pagination breaks, just pure continuous Excel scrolling.
 *
 * Built-in Excel capabilities:
 * - Cursor-drag rectangular cell selection, row-header drag selection, column-header
 *   drag selection, and top-left corner Select-All
 * - 4-directional Excel fill-handle drag (down, up, left, right) + double-click auto-fill
 * - Excel Name Box (`B4:D8`) & Formula/Value Bar with live validation error inspection
 * - Full keyboard navigation (Arrows, Shift+Arrows, Ctrl+Arrows, Tab, Enter, F2,
 *   direct-type editing, Delete/Backspace, Ctrl+A, Ctrl+Z/Y) with auto-scroll into view
 * - Excel-compatible TSV Copy/Cut/Paste (`Ctrl+C`, `Ctrl+X`, `Ctrl+V`)
 * - Drag-to-resize column widths, bottom Excel Sheet Tab + Go-to-Row jumper + live
 *   status-bar aggregations (Count, Sum, Average, Min, Max)
 */

import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type ClipboardEvent,
  type KeyboardEvent,
  type ReactNode,
} from 'react';
import type { ColumnRecord } from '../core/schema/defineSheetSchema.js';
import type { ValidationResult } from '../core/validator/validateWorkbook.js';
import type { CellEditEntry } from '../react/useSheetValidator.js';
import { EditHistoryDrawer } from './EditHistoryDrawer.js';
import {
  colIndexToLetter,
  computeFillPreview,
  computeScrollTopForRow,
  computeSelectionStats,
  computeVirtualWindow,
  formatRangeRef,
  normalizeRange,
  parseClipboardTsv,
  serializeRangeToTsv,
  type CellRange,
  type FillPreviewBounds,
} from './gridUtils.js';
import { SheetSelect } from './SheetSelect.js';
import { cx, slotProps, type SheetGuardStylingProps } from './types.js';

export type GridFilterMode = 'all' | 'errors' | 'valid';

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
  /** Initial filter tab (`'all'` by default so the full Excel sheet is immediately visible). */
  defaultFilterMode?: GridFilterMode;
  /** Render the sticky `Check / Status` column (`Valid` / `N err` pills) beside row numbers (default: `true`). */
  showStatusColumn?: boolean;
  /** Render compact column data-type badges (`STR`, `NUM`, `DATE`, `ENUM`) in Row 1 headers (default: `true`). */
  showTypeBadges?: boolean;
  /** Lock cells to read-only Excel Viewer mode (default: `false`). */
  readOnly?: boolean;
  /** Optional custom actions injected into the grid toolbar (e.g. Auto-Fix buttons). */
  toolbarActions?: ReactNode;
  /** Viewport max height in pixels for the virtualized scroll container (default: `520`). */
  height?: number;
  /** Fixed row height in pixels used by the virtual scroll engine (default: `34`). */
  rowHeight?: number;
  /** @deprecated SheetGrid now uses continuous million-row virtual scrolling instead of pagination. */
  defaultPageSize?: number;
}

type DragMode = 'none' | 'cell' | 'row' | 'col' | 'fill' | 'resize-col';

interface ContextMenuState {
  x: number;
  y: number;
  target: 'cell' | 'row' | 'col';
  visPos: number;
  colIdx: number;
}

const numberFmt = new Intl.NumberFormat();
const decimalFmt = new Intl.NumberFormat(undefined, { maximumFractionDigits: 4 });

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
  defaultFilterMode = 'all',
  showStatusColumn = true,
  showTypeBadges = true,
  readOnly = false,
  toolbarActions,
  height = 520,
  rowHeight = 34,
  unstyled,
  classNames,
  styles,
  theme,
}: SheetGridProps<TColumns>) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles, theme };
  const [historyOpen, setHistoryOpen] = useState(false);

  const [filterMode, setFilterMode] = useState<GridFilterMode>(defaultFilterMode);
  const [searchQuery, setSearchQuery] = useState('');
  const [jumpRowInput, setJumpRowInput] = useState('');
  const [selected, setSelected] = useState<{ rowIndex: number; colIndex: number } | null>(null);
  const [cellRange, setCellRange] = useState<CellRange | null>(null);
  const [selectedRows, setSelectedRows] = useState<Set<number>>(() => new Set());
  const [editing, setEditing] = useState<{ rowIndex: number; colIndex: number; draft: string } | null>(
    null,
  );
  const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
  const [findOpen, setFindOpen] = useState(false);
  const [findText, setFindText] = useState('');
  const [replaceText, setReplaceText] = useState('');
  const [errorCursor, setErrorCursor] = useState(0);
  const [colWidths, setColWidths] = useState<Record<number, number>>({});
  const [fillPreview, setFillPreview] = useState<FillPreviewBounds | null>(null);
  const [isDraggingUI, setIsDraggingUI] = useState(false);
  const [contextMenu, setContextMenu] = useState<ContextMenuState | null>(null);

  // Virtual scroll state
  const [scrollTop, setScrollTop] = useState(0);
  const [viewportHeight, setViewportHeight] = useState(height);

  // Refs for smooth pointer tracking without stale closure issues during drag gestures.
  const tableWrapRef = useRef<HTMLDivElement | null>(null);
  const scrollRafRef = useRef<number | null>(null);
  const dragModeRef = useRef<DragMode>('none');
  const resizeStateRef = useRef<{ colIdx: number; startX: number; startWidth: number } | null>(null);
  const lastCheckedVisPosRef = useRef<number | null>(null);
  const lastRowHeaderAnchorRef = useRef<number | null>(null);
  const lastColHeaderAnchorRef = useRef<number | null>(null);

  const headers = result.headers.rawHeaders;
  const colCount = headers.length;

  // Filter row indices without cloning `result.matrix`.
  const filteredRowIndices = useMemo(() => {
    void revision;
    let baseIndices: readonly number[];
    if (filterMode === 'errors') {
      baseIndices = result.invalidRowIndices;
    } else if (filterMode === 'valid') {
      const valid: number[] = [];
      for (let i = 0; i < result.totalRows; i++) {
        if (!result.errors.has(i)) valid.push(i);
      }
      baseIndices = valid;
    } else {
      baseIndices = Array.from({ length: result.totalRows }, (_, i) => i);
    }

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

  // Track scrollable viewport height dynamically so virtual window adapts to resizes.
  useEffect(() => {
    const el = tableWrapRef.current;
    if (!el) return;
    const updateSize = () => {
      const measured = el.clientHeight;
      if (measured > 0) setViewportHeight(measured);
    };
    updateSize();
    if (typeof ResizeObserver !== 'undefined') {
      const ro = new ResizeObserver(updateSize);
      ro.observe(el);
      return () => ro.disconnect();
    }
    return undefined;
  }, []);

  // Reset scroll and range when filter or search query changes.
  useEffect(() => {
    setCellRange(null);
    setFillPreview(null);
    setFormulaDraft(null);
    setScrollTop(0);
    if (tableWrapRef.current) {
      tableWrapRef.current.scrollTop = 0;
    }
  }, [filterMode, searchQuery]);

  const virtualWindow = useMemo(
    () => computeVirtualWindow(totalFiltered, rowHeight, viewportHeight, scrollTop, 8),
    [totalFiltered, rowHeight, viewportHeight, scrollTop],
  );

  const handleContainerScroll = useCallback(() => {
    const el = tableWrapRef.current;
    if (!el) return;
    if (scrollRafRef.current !== null) return;
    scrollRafRef.current = window.requestAnimationFrame(() => {
      scrollRafRef.current = null;
      if (tableWrapRef.current) {
        setScrollTop(tableWrapRef.current.scrollTop);
      }
    });
  }, []);

  useEffect(() => {
    return () => {
      if (scrollRafRef.current !== null) {
        window.cancelAnimationFrame(scrollRafRef.current);
      }
    };
  }, []);

  const scrollRowPosIntoView = useCallback(
    (targetPos: number, align: 'nearest' | 'center' = 'nearest') => {
      const el = tableWrapRef.current;
      if (!el || totalFiltered === 0) return;

      const clamped = Math.max(0, Math.min(totalFiltered - 1, targetPos));
      if (align === 'nearest') {
        if (clamped >= virtualWindow.visibleStart && clamped <= virtualWindow.visibleEnd) {
          return;
        }
      }

      const visibleCount = Math.max(1, Math.floor(viewportHeight / rowHeight));
      const desiredStart =
        align === 'center'
          ? Math.max(0, clamped - Math.floor(visibleCount / 2))
          : clamped < virtualWindow.visibleStart
            ? clamped
            : Math.max(0, clamped - visibleCount + 2);

      const nextTop = computeScrollTopForRow(desiredStart, totalFiltered, rowHeight, viewportHeight);
      el.scrollTop = nextTop;
      setScrollTop(nextTop);
    },
    [totalFiltered, virtualWindow.visibleStart, virtualWindow.visibleEnd, viewportHeight, rowHeight],
  );

  const normalizedRange = useMemo(() => normalizeRange(cellRange), [cellRange]);

  const selectedCellCount = normalizedRange
    ? (normalizedRange.maxRow - normalizedRange.minRow + 1) *
      (normalizedRange.maxCol - normalizedRange.minCol + 1)
    : 0;

  // Compute live Excel status-bar stats (capped at 100k cells per frame for instant responsiveness).
  const selectionStats = useMemo(() => {
    void revision;
    if (!normalizedRange || selectedCellCount > 100_000) return null;
    return computeSelectionStats(normalizedRange, filteredRowIndices, result.matrix);
  }, [normalizedRange, selectedCellCount, filteredRowIndices, result.matrix, revision]);

  const rangeRefLabel = useMemo(
    () => formatRangeRef(normalizedRange, filteredRowIndices),
    [normalizedRange, filteredRowIndices],
  );

  // Full rows selected via row headers (every column included in range).
  const rangeSelectedFullRowIndices = useMemo(() => {
    if (!normalizedRange || colCount === 0) return [];
    if (normalizedRange.minCol !== 0 || normalizedRange.maxCol !== colCount - 1) return [];
    const rows: number[] = [];
    for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
      const rIdx = filteredRowIndices[visPos];
      if (rIdx !== undefined) rows.push(rIdx);
    }
    return rows;
  }, [normalizedRange, colCount, filteredRowIndices]);

  const focusGrid = useCallback(() => {
    tableWrapRef.current?.focus({ preventScroll: true });
  }, []);

  const selectSingleCell = useCallback(
    (visPos: number, colIdx: number) => {
      if (totalFiltered === 0 || colCount === 0) return;
      const clampedVis = Math.max(0, Math.min(totalFiltered - 1, visPos));
      const clampedCol = Math.max(0, Math.min(colCount - 1, colIdx));
      const rowIndex = filteredRowIndices[clampedVis];
      if (rowIndex === undefined) return;
      setSelected({ rowIndex, colIndex: clampedCol });
      setCellRange({
        anchorVisPos: clampedVis,
        anchorCol: clampedCol,
        focusVisPos: clampedVis,
        focusCol: clampedCol,
      });
      setFormulaDraft(null);
      scrollRowPosIntoView(clampedVis, 'nearest');
    },
    [totalFiltered, colCount, filteredRowIndices, scrollRowPosIntoView],
  );

  const commitEdit = useCallback(
    (moveAfter?: 'down' | 'up' | 'right' | 'left') => {
      if (!editing) return;
      onPatchCell(editing.rowIndex, editing.colIndex, editing.draft);
      const currentVisPos = filteredRowIndices.indexOf(editing.rowIndex);
      const currentCol = editing.colIndex;
      setEditing(null);
      setFormulaDraft(null);

      if (moveAfter && currentVisPos !== -1) {
        const nextVis =
          moveAfter === 'down'
            ? currentVisPos + 1
            : moveAfter === 'up'
              ? currentVisPos - 1
              : currentVisPos;
        const nextCol =
          moveAfter === 'right'
            ? currentCol + 1
            : moveAfter === 'left'
              ? currentCol - 1
              : currentCol;
        selectSingleCell(nextVis, nextCol);
      }
      focusGrid();
    },
    [editing, onPatchCell, filteredRowIndices, selectSingleCell, focusGrid],
  );

  const clearSelectedRange = useCallback(() => {
    if (!normalizedRange) return;
    for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
      const rowIndex = filteredRowIndices[visPos];
      if (rowIndex === undefined) continue;
      for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
        onPatchCell(rowIndex, colIdx, '');
      }
    }
    setFormulaDraft(null);
  }, [normalizedRange, filteredRowIndices, onPatchCell]);

  // Apply 4-directional Excel fill-handle values when the drag completes.
  const applyFillPreview = useCallback(
    (source: NonNullable<typeof normalizedRange>, preview: FillPreviewBounds) => {
      const srcHeight = source.maxRow - source.minRow + 1;
      const srcWidth = source.maxCol - source.minCol + 1;

      if (preview.direction === 'down' || preview.direction === 'up') {
        for (let targetVis = preview.minRow; targetVis <= preview.maxRow; targetVis++) {
          const targetRowIdx = filteredRowIndices[targetVis];
          if (targetRowIdx === undefined) continue;
          const rawOffset =
            preview.direction === 'down'
              ? (targetVis - (source.maxRow + 1)) % srcHeight
              : (srcHeight - 1 - ((source.minRow - 1 - targetVis) % srcHeight)) % srcHeight;
          const srcRowIdx = filteredRowIndices[source.minRow + rawOffset];
          if (srcRowIdx === undefined) continue;
          for (let colIdx = source.minCol; colIdx <= source.maxCol; colIdx++) {
            const srcVal = result.matrix[srcRowIdx]?.[colIdx] ?? '';
            onPatchCell(targetRowIdx, colIdx, srcVal);
          }
        }
      } else {
        for (let visPos = source.minRow; visPos <= source.maxRow; visPos++) {
          const rowIdx = filteredRowIndices[visPos];
          if (rowIdx === undefined) continue;
          for (let targetCol = preview.minCol; targetCol <= preview.maxCol; targetCol++) {
            const rawOffset =
              preview.direction === 'right'
                ? (targetCol - (source.maxCol + 1)) % srcWidth
                : (srcWidth - 1 - ((source.minCol - 1 - targetCol) % srcWidth)) % srcWidth;
            const srcVal = result.matrix[rowIdx]?.[source.minCol + rawOffset] ?? '';
            onPatchCell(rowIdx, targetCol, srcVal);
          }
        }
      }

      setCellRange({
        anchorVisPos: Math.min(source.minRow, preview.minRow),
        anchorCol: Math.min(source.minCol, preview.minCol),
        focusVisPos: Math.max(source.maxRow, preview.maxRow),
        focusCol: Math.max(source.maxCol, preview.maxCol),
      });
    },
    [filteredRowIndices, result.matrix, onPatchCell],
  );

  // Double-clicking the Excel fill handle auto-fills down to the end of the visible viewport (or end of dataset).
  const handleFillHandleDoubleClick = useCallback(() => {
    if (!normalizedRange || totalFiltered === 0) return;
    const targetEnd = Math.min(totalFiltered - 1, Math.max(virtualWindow.visibleEnd, normalizedRange.maxRow));
    if (normalizedRange.maxRow >= targetEnd) return;
    applyFillPreview(normalizedRange, {
      minRow: normalizedRange.maxRow + 1,
      maxRow: targetEnd,
      minCol: normalizedRange.minCol,
      maxCol: normalizedRange.maxCol,
      direction: 'down',
    });
  }, [normalizedRange, totalFiltered, virtualWindow.visibleEnd, applyFillPreview]);

  // Global mousemove (for column resizing + edge auto-scroll) and mouseup (commit drags).
  useEffect(() => {
    const handleMouseMove = (e: MouseEvent) => {
      if (dragModeRef.current === 'resize-col' && resizeStateRef.current) {
        const { colIdx, startX, startWidth } = resizeStateRef.current;
        const nextWidth = Math.max(72, Math.min(640, startWidth + (e.clientX - startX)));
        setColWidths((prev) => ({ ...prev, [colIdx]: nextWidth }));
        return;
      }

      if (dragModeRef.current !== 'none' && tableWrapRef.current) {
        const rect = tableWrapRef.current.getBoundingClientRect();
        const edgeThreshold = 28;
        const scrollStep = 22;
        if (e.clientY > rect.bottom - edgeThreshold) {
          tableWrapRef.current.scrollTop += scrollStep;
        } else if (e.clientY < rect.top + edgeThreshold + 36) {
          tableWrapRef.current.scrollTop -= scrollStep;
        }
        if (e.clientX > rect.right - edgeThreshold) {
          tableWrapRef.current.scrollLeft += scrollStep;
        } else if (e.clientX < rect.left + edgeThreshold + 52) {
          tableWrapRef.current.scrollLeft -= scrollStep;
        }
      }
    };

    const handleMouseUp = () => {
      if (dragModeRef.current === 'fill' && normalizedRange && fillPreview) {
        applyFillPreview(normalizedRange, fillPreview);
      }

      if (dragModeRef.current !== 'none') {
        dragModeRef.current = 'none';
        resizeStateRef.current = null;
        setFillPreview(null);
        setIsDraggingUI(false);
      }
    };

    window.addEventListener('mousemove', handleMouseMove);
    window.addEventListener('mouseup', handleMouseUp);
    return () => {
      window.removeEventListener('mousemove', handleMouseMove);
      window.removeEventListener('mouseup', handleMouseUp);
    };
  }, [normalizedRange, fillPreview, applyFillPreview]);

  // Dismiss the right-click context menu on outside click, scroll, resize, or Escape.
  useEffect(() => {
    if (!contextMenu) return;
    const close = () => setContextMenu(null);
    const onKeyDown = (e: globalThis.KeyboardEvent) => {
      if (e.key === 'Escape') setContextMenu(null);
    };
    window.addEventListener('mousedown', close);
    window.addEventListener('resize', close);
    window.addEventListener('keydown', onKeyDown);
    return () => {
      window.removeEventListener('mousedown', close);
      window.removeEventListener('resize', close);
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [contextMenu]);

  // Copy selected range to system clipboard in Excel-compatible TSV format.
  const copySelectionToClipboard = useCallback(async () => {
    if (!normalizedRange) return;
    const tsv = serializeRangeToTsv(normalizedRange, filteredRowIndices, result.matrix);
    try {
      await navigator.clipboard.writeText(tsv);
    } catch {
      const textarea = document.createElement('textarea');
      textarea.value = tsv;
      textarea.style.position = 'fixed';
      textarea.style.opacity = '0';
      document.body.appendChild(textarea);
      textarea.select();
      document.execCommand('copy');
      document.body.removeChild(textarea);
    }
  }, [normalizedRange, filteredRowIndices, result.matrix]);

  // Paste parsed TSV text directly into the active selection (shared by Ctrl+V and Context Menu Paste).
  const pasteTsvText = useCallback(
    (text: string) => {
      if (!text || !normalizedRange) return;
      const parsed = parseClipboardTsv(text);
      if (parsed.length === 0) return;

      const isSingleValue = parsed.length === 1 && parsed[0]!.length === 1;
      if (isSingleValue && selectedCellCount > 1) {
        const val = parsed[0]![0] ?? '';
        for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
          const rIdx = filteredRowIndices[visPos];
          if (rIdx === undefined) continue;
          for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
            onPatchCell(rIdx, colIdx, val);
          }
        }
        return;
      }

      const startVis = normalizedRange.minRow;
      const startCol = normalizedRange.minCol;
      let lastFilledVis = startVis;
      let lastFilledCol = startCol;

      for (let r = 0; r < parsed.length; r++) {
        const targetVis = startVis + r;
        const rIdx = filteredRowIndices[targetVis];
        if (rIdx === undefined) break;
        const rowValues = parsed[r]!;
        for (let c = 0; c < rowValues.length; c++) {
          const targetCol = startCol + c;
          if (targetCol >= colCount) break;
          onPatchCell(rIdx, targetCol, rowValues[c] ?? '');
          lastFilledVis = Math.max(lastFilledVis, targetVis);
          lastFilledCol = Math.max(lastFilledCol, targetCol);
        }
      }

      setCellRange({
        anchorVisPos: startVis,
        anchorCol: startCol,
        focusVisPos: lastFilledVis,
        focusCol: lastFilledCol,
      });
      setFormulaDraft(null);
    },
    [normalizedRange, selectedCellCount, filteredRowIndices, colCount, onPatchCell],
  );

  // Paste TSV/Excel data starting at the top-left of the active range.
  const handleGridPaste = useCallback(
    (e: ClipboardEvent<HTMLDivElement>) => {
      if (editing) return;
      const target = e.target as HTMLElement | null;
      if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA')) return;

      const text = e.clipboardData.getData('text/plain');
      if (!text || !normalizedRange) return;

      e.preventDefault();
      pasteTsvText(text);
    },
    [editing, normalizedRange, pasteTsvText],
  );

  // Excel Ctrl+D: copy top row of selection down across every row in selection.
  const fillDownSelection = useCallback(() => {
    if (!normalizedRange || normalizedRange.maxRow <= normalizedRange.minRow) return;
    const srcRowIdx = filteredRowIndices[normalizedRange.minRow];
    if (srcRowIdx === undefined) return;
    for (let visPos = normalizedRange.minRow + 1; visPos <= normalizedRange.maxRow; visPos++) {
      const targetRowIdx = filteredRowIndices[visPos];
      if (targetRowIdx === undefined) continue;
      for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
        onPatchCell(targetRowIdx, colIdx, result.matrix[srcRowIdx]?.[colIdx] ?? '');
      }
    }
  }, [normalizedRange, filteredRowIndices, result.matrix, onPatchCell]);

  // Excel Ctrl+R: copy leftmost column of selection right across every column in selection.
  const fillRightSelection = useCallback(() => {
    if (!normalizedRange || normalizedRange.maxCol <= normalizedRange.minCol) return;
    for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
      const rowIdx = filteredRowIndices[visPos];
      if (rowIdx === undefined) continue;
      const srcVal = result.matrix[rowIdx]?.[normalizedRange.minCol] ?? '';
      for (let colIdx = normalizedRange.minCol + 1; colIdx <= normalizedRange.maxCol; colIdx++) {
        onPatchCell(rowIdx, colIdx, srcVal);
      }
    }
  }, [normalizedRange, filteredRowIndices, result.matrix, onPatchCell]);

  // Trim leading/trailing whitespace across all cells in the active selection.
  const trimSelectedRange = useCallback(() => {
    if (!normalizedRange) return;
    for (let visPos = normalizedRange.minRow; visPos <= normalizedRange.maxRow; visPos++) {
      const rowIdx = filteredRowIndices[visPos];
      if (rowIdx === undefined) continue;
      for (let colIdx = normalizedRange.minCol; colIdx <= normalizedRange.maxCol; colIdx++) {
        const cur = result.matrix[rowIdx]?.[colIdx] ?? '';
        const trimmed = cur.trim();
        if (trimmed !== cur) {
          onPatchCell(rowIdx, colIdx, trimmed);
        }
      }
    }
  }, [normalizedRange, filteredRowIndices, result.matrix, onPatchCell]);

  // Open viewport-clamped Excel right-click context menu.
  const openContextMenu = useCallback(
    (clientX: number, clientY: number, target: 'cell' | 'row' | 'col', visPos: number, colIdx: number) => {
      const menuW = 236;
      const menuH = 340;
      const vw = typeof window !== 'undefined' ? window.innerWidth : 1280;
      const vh = typeof window !== 'undefined' ? window.innerHeight : 800;
      const x = Math.max(8, Math.min(clientX, vw - menuW - 8));
      const y = Math.max(8, Math.min(clientY, vh - menuH - 8));
      setContextMenu({ x, y, target, visPos, colIdx });
    },
    [],
  );

  // Full Excel keyboard navigation, editing triggers, and shortcuts.
  const handleGridKeyDown = useCallback(
    (e: KeyboardEvent<HTMLDivElement>) => {
      if (editing) return;
      const target = e.target as HTMLElement | null;
      if (target && (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA')) return;

      const isMod = e.ctrlKey || e.metaKey;

      if (isMod && e.key.toLowerCase() === 'z') {
        e.preventDefault();
        if (e.shiftKey) {
          if (canRedo && onRedo) onRedo();
        } else if (canUndo && onUndo) {
          onUndo();
        }
        return;
      }
      if (isMod && e.key.toLowerCase() === 'y') {
        e.preventDefault();
        if (canRedo && onRedo) onRedo();
        return;
      }

      if (isMod && e.key.toLowerCase() === 'a') {
        if (totalFiltered > 0 && colCount > 0) {
          e.preventDefault();
          setSelected({ rowIndex: filteredRowIndices[0]!, colIndex: 0 });
          setCellRange({
            anchorVisPos: 0,
            anchorCol: 0,
            focusVisPos: totalFiltered - 1,
            focusCol: colCount - 1,
          });
        }
        return;
      }

      if (isMod && e.key.toLowerCase() === 'c' && normalizedRange) {
        e.preventDefault();
        void copySelectionToClipboard();
        return;
      }
      if (isMod && e.key.toLowerCase() === 'x' && normalizedRange) {
        e.preventDefault();
        void copySelectionToClipboard();
        clearSelectedRange();
        return;
      }
      if (isMod && e.key.toLowerCase() === 'd' && normalizedRange) {
        e.preventDefault();
        fillDownSelection();
        return;
      }
      if (isMod && e.key.toLowerCase() === 'r' && normalizedRange) {
        e.preventDefault();
        fillRightSelection();
        return;
      }

      if ((e.key === 'Delete' || e.key === 'Backspace') && normalizedRange) {
        e.preventDefault();
        clearSelectedRange();
        return;
      }

      if (e.key === 'Escape' && cellRange) {
        e.preventDefault();
        setCellRange({
          anchorVisPos: cellRange.anchorVisPos,
          anchorCol: cellRange.anchorCol,
          focusVisPos: cellRange.anchorVisPos,
          focusCol: cellRange.anchorCol,
        });
        return;
      }

      const maxVis = totalFiltered - 1;
      const maxCol = colCount - 1;
      if (maxVis < 0 || maxCol < 0) return;

      const cur = cellRange ?? {
        anchorVisPos: virtualWindow.visibleStart,
        anchorCol: 0,
        focusVisPos: virtualWindow.visibleStart,
        focusCol: 0,
      };

      if (
        e.key === 'ArrowUp' ||
        e.key === 'ArrowDown' ||
        e.key === 'ArrowLeft' ||
        e.key === 'ArrowRight'
      ) {
        e.preventDefault();
        const baseVis = e.shiftKey ? cur.focusVisPos : cur.anchorVisPos;
        const baseCol = e.shiftKey ? cur.focusCol : cur.anchorCol;

        let nextVis = baseVis;
        let nextCol = baseCol;

        if (e.key === 'ArrowUp') nextVis = isMod ? 0 : Math.max(0, baseVis - 1);
        if (e.key === 'ArrowDown') nextVis = isMod ? maxVis : Math.min(maxVis, baseVis + 1);
        if (e.key === 'ArrowLeft') nextCol = isMod ? 0 : Math.max(0, baseCol - 1);
        if (e.key === 'ArrowRight') nextCol = isMod ? maxCol : Math.min(maxCol, baseCol + 1);

        if (e.shiftKey) {
          setCellRange({
            anchorVisPos: cur.anchorVisPos,
            anchorCol: cur.anchorCol,
            focusVisPos: nextVis,
            focusCol: nextCol,
          });
          scrollRowPosIntoView(nextVis, 'nearest');
        } else {
          selectSingleCell(nextVis, nextCol);
        }
        return;
      }

      if (e.key === 'Tab') {
        e.preventDefault();
        const nextCol = e.shiftKey
          ? Math.max(0, cur.anchorCol - 1)
          : Math.min(maxCol, cur.anchorCol + 1);
        selectSingleCell(cur.anchorVisPos, nextCol);
        return;
      }

      if (e.key === 'Enter') {
        e.preventDefault();
        const nextVis = e.shiftKey
          ? Math.max(0, cur.anchorVisPos - 1)
          : Math.min(maxVis, cur.anchorVisPos + 1);
        selectSingleCell(nextVis, cur.anchorCol);
        return;
      }

      if (e.key === 'F2') {
        const anchorRowIdx = filteredRowIndices[cur.anchorVisPos];
        if (anchorRowIdx !== undefined) {
          e.preventDefault();
          const currentVal = result.matrix[anchorRowIdx]?.[cur.anchorCol] ?? '';
          setEditing({ rowIndex: anchorRowIdx, colIndex: cur.anchorCol, draft: currentVal });
        }
        return;
      }

      if (!isMod && !e.altKey && e.key.length === 1 && cellRange) {
        const anchorRowIdx = filteredRowIndices[cellRange.anchorVisPos];
        if (anchorRowIdx !== undefined) {
          e.preventDefault();
          setEditing({
            rowIndex: anchorRowIdx,
            colIndex: cellRange.anchorCol,
            draft: e.key,
          });
        }
      }
    },
    [
      editing,
      canUndo,
      canRedo,
      onUndo,
      onRedo,
      totalFiltered,
      colCount,
      filteredRowIndices,
      normalizedRange,
      copySelectionToClipboard,
      clearSelectedRange,
      fillDownSelection,
      fillRightSelection,
      cellRange,
      virtualWindow.visibleStart,
      scrollRowPosIntoView,
      selectSingleCell,
      result.matrix,
    ],
  );

  // Header & row selection helpers
  const selectAllFilteredCells = () => {
    if (totalFiltered === 0 || colCount === 0) return;
    setSelected({ rowIndex: filteredRowIndices[0]!, colIndex: 0 });
    setCellRange({
      anchorVisPos: 0,
      anchorCol: 0,
      focusVisPos: totalFiltered - 1,
      focusCol: colCount - 1,
    });
    setFormulaDraft(null);
    focusGrid();
  };

  const handleRowHeaderMouseDown = (visPos: number, rowIndex: number, shiftKey: boolean) => {
    if (colCount === 0) return;
    setSelected({ rowIndex, colIndex: 0 });
    setFormulaDraft(null);
    focusGrid();

    if (shiftKey && lastRowHeaderAnchorRef.current !== null) {
      setCellRange({
        anchorVisPos: lastRowHeaderAnchorRef.current,
        anchorCol: 0,
        focusVisPos: visPos,
        focusCol: colCount - 1,
      });
    } else {
      lastRowHeaderAnchorRef.current = visPos;
      dragModeRef.current = 'row';
      setIsDraggingUI(true);
      setCellRange({
        anchorVisPos: visPos,
        anchorCol: 0,
        focusVisPos: visPos,
        focusCol: colCount - 1,
      });
    }
  };

  const handleColHeaderMouseDown = (colIdx: number, shiftKey: boolean) => {
    if (totalFiltered === 0) return;
    setSelected({ rowIndex: filteredRowIndices[0]!, colIndex: colIdx });
    setFormulaDraft(null);
    focusGrid();

    if (shiftKey && lastColHeaderAnchorRef.current !== null) {
      setCellRange({
        anchorVisPos: 0,
        anchorCol: lastColHeaderAnchorRef.current,
        focusVisPos: totalFiltered - 1,
        focusCol: colIdx,
      });
    } else {
      lastColHeaderAnchorRef.current = colIdx;
      dragModeRef.current = 'col';
      setIsDraggingUI(true);
      setCellRange({
        anchorVisPos: 0,
        anchorCol: colIdx,
        focusVisPos: totalFiltered - 1,
        focusCol: colIdx,
      });
    }
  };

  const toggleRowSelection = (rowIndex: number, visPos: number, shiftKey: boolean) => {
    setSelectedRows((prev) => {
      const next = new Set(prev);
      if (shiftKey && lastCheckedVisPosRef.current !== null) {
        const start = Math.min(lastCheckedVisPosRef.current, visPos);
        const end = Math.max(lastCheckedVisPosRef.current, visPos);
        for (let i = start; i <= end; i++) {
          const rIdx = filteredRowIndices[i];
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

  const allFilteredChecked =
    totalFiltered > 0 && selectedRows.size >= totalFiltered;

  const toggleAllFilteredRows = () => {
    setSelectedRows((prev) => {
      if (allFilteredChecked) return new Set();
      const next = new Set(prev);
      for (let i = 0; i < filteredRowIndices.length; i++) {
        next.add(filteredRowIndices[i]!);
      }
      return next;
    });
  };

  const rowsPendingDelete =
    selectedRows.size > 0 ? Array.from(selectedRows) : rangeSelectedFullRowIndices;

  const handleDeleteSelectedRows = () => {
    if (!onDeleteRows || rowsPendingDelete.length === 0) return;
    onDeleteRows(rowsPendingDelete);
    setSelectedRows(new Set());
    setCellRange(null);
    setSelected(null);
    setFormulaDraft(null);
  };

  const handleJumpNextError = () => {
    const invalidRows = result.invalidRowIndices;
    if (invalidRows.length === 0) return;
    const targetRowIdx = invalidRows[errorCursor % invalidRows.length]!;
    setErrorCursor((c) => c + 1);
    const rowErrs = result.errors.get(targetRowIdx);
    const firstErrCol = rowErrs ? Number(Object.keys(rowErrs)[0] ?? 0) : 0;

    const pos = filteredRowIndices.indexOf(targetRowIdx);
    if (pos !== -1) {
      setSelected({ rowIndex: targetRowIdx, colIndex: firstErrCol });
      setCellRange({
        anchorVisPos: pos,
        anchorCol: firstErrCol,
        focusVisPos: pos,
        focusCol: firstErrCol,
      });
      scrollRowPosIntoView(pos, 'center');
      focusGrid();
    } else {
      setFilterMode('errors');
      setSearchQuery('');
      const errPos = Math.max(0, invalidRows.indexOf(targetRowIdx));
      setSelected({ rowIndex: targetRowIdx, colIndex: firstErrCol });
      setCellRange({
        anchorVisPos: errPos,
        anchorCol: firstErrCol,
        focusVisPos: errPos,
        focusCol: firstErrCol,
      });
      window.requestAnimationFrame(() => scrollRowPosIntoView(errPos, 'center'));
    }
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

  // Active cell details for the Excel Formula / Name Box bar.
  const activeAnchorRowIdx =
    cellRange !== null ? filteredRowIndices[cellRange.anchorVisPos] : selected?.rowIndex;
  const activeAnchorColIdx =
    cellRange !== null ? cellRange.anchorCol : selected?.colIndex;
  const activeCellValue =
    activeAnchorRowIdx !== undefined && activeAnchorColIdx !== undefined
      ? (result.matrix[activeAnchorRowIdx]?.[activeAnchorColIdx] ?? '')
      : '';
  const activeCellError =
    activeAnchorRowIdx !== undefined && activeAnchorColIdx !== undefined
      ? result.errors.get(activeAnchorRowIdx)?.[activeAnchorColIdx]
      : undefined;

  const isAllSelected =
    normalizedRange !== null &&
    totalFiltered > 0 &&
    colCount > 0 &&
    normalizedRange.minRow === 0 &&
    normalizedRange.maxRow === totalFiltered - 1 &&
    normalizedRange.minCol === 0 &&
    normalizedRange.maxCol === colCount - 1;

  const totalColSpan = headers.length + (onDeleteRows && !readOnly ? 2 : 1) + (showStatusColumn ? 1 : 0);
  const effectiveDeleteRows = readOnly ? undefined : onDeleteRows;

  // Slice ONLY the virtual window (~35 DOM rows) from `filteredRowIndices`.
  const renderedPositions = useMemo(() => {
    const items: Array<{ visPos: number; rowIndex: number }> = [];
    for (let p = virtualWindow.startIndex; p < virtualWindow.endIndex; p++) {
      const rIdx = filteredRowIndices[p];
      if (rIdx !== undefined) {
        items.push({ visPos: p, rowIndex: rIdx });
      }
    }
    return items;
  }, [virtualWindow.startIndex, virtualWindow.endIndex, filteredRowIndices]);

  return (
    <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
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
            onClick={() => setFilterMode('all')}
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
            onClick={() => setFilterMode('errors')}
          >
            Errors ({numberFmt.format(result.invalidRowCount)})
          </button>
          <button
            type="button"
            {...slotProps(
              'filterButton',
              'sg-filter-btn',
              styling,
              cx(
                filterMode === 'valid' && !unstyled && 'sg-filter-btn-active',
                filterMode === 'valid' && classNames?.filterButtonActive,
              ),
            )}
            onClick={() => setFilterMode('valid')}
          >
            Valid ({numberFmt.format(result.validRowCount)})
          </button>
        </div>

        <div className={!unstyled ? 'sg-actions' : undefined}>
          {toolbarActions}
          <input
            type="search"
            placeholder="Search rows..."
            value={searchQuery}
            {...slotProps('searchInput', 'sg-input', styling)}
            onChange={(e) => setSearchQuery(e.target.value)}
          />

          {effectiveDeleteRows && rowsPendingDelete.length > 0 && (
            <button
              type="button"
              {...slotProps('dangerButton', 'sg-btn sg-btn-danger sg-btn-sm', styling)}
              onClick={handleDeleteSelectedRows}
            >
              Delete Rows ({numberFmt.format(rowsPendingDelete.length)})
            </button>
          )}

          {!readOnly && selectedCellCount > 1 && (
            <button
              type="button"
              {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary sg-btn-sm', styling)}
              onClick={clearSelectedRange}
              title="Clear values in selected cells (Delete)"
            >
              Clear ({numberFmt.format(selectedCellCount)})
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

          {contextMenu && (
        <div
          role="menu"
          aria-label="Spreadsheet cell actions"
          className={!unstyled ? 'sg-context-menu' : undefined}
          data-sg-theme={theme}
          style={{ left: contextMenu.x, top: contextMenu.y }}
          onMouseDown={(e) => e.stopPropagation()}
          onContextMenu={(e) => e.preventDefault()}
        >
          <div className={!unstyled ? 'sg-context-header' : undefined}>
            <span>{rangeRefLabel}</span>
            {selectedCellCount > 1 && (
              <span className={!unstyled ? 'sg-context-badge' : undefined}>
                {numberFmt.format(selectedCellCount)} cells
              </span>
            )}
          </div>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              void copySelectionToClipboard();
              clearSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Cut</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+X</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              void copySelectionToClipboard();
              setContextMenu(null);
            }}
          >
            <span>Copy</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+C</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              setContextMenu(null);
              if (typeof navigator !== 'undefined' && navigator.clipboard?.readText) {
                void navigator.clipboard.readText().then((txt) => {
                  if (txt) pasteTsvText(txt);
                }).catch(() => undefined);
              }
            }}
          >
            <span>Paste</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+V</span>
          </button>

          <div className={!unstyled ? 'sg-context-sep' : undefined} />

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              const targetRowIdx = filteredRowIndices[contextMenu.visPos];
              if (targetRowIdx !== undefined) {
                setEditing({
                  rowIndex: targetRowIdx,
                  colIndex: contextMenu.colIdx,
                  draft: result.matrix[targetRowIdx]?.[contextMenu.colIdx] ?? '',
                });
              }
              setContextMenu(null);
            }}
          >
            <span>Edit Cell</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>F2</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              clearSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Clear Contents</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Del</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              trimSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Trim Whitespace</span>
          </button>

          {normalizedRange && normalizedRange.maxRow > normalizedRange.minRow && (
            <button
              type="button"
              role="menuitem"
              className={!unstyled ? 'sg-context-item' : undefined}
              onClick={() => {
                fillDownSelection();
                setContextMenu(null);
              }}
            >
              <span>Fill Down</span>
              <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+D</span>
            </button>
          )}

          {normalizedRange && normalizedRange.maxCol > normalizedRange.minCol && (
            <button
              type="button"
              role="menuitem"
              className={!unstyled ? 'sg-context-item' : undefined}
              onClick={() => {
                fillRightSelection();
                setContextMenu(null);
              }}
            >
              <span>Fill Right</span>
              <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+R</span>
            </button>
          )}

          <div className={!unstyled ? 'sg-context-sep' : undefined} />

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              const rIdx = filteredRowIndices[contextMenu.visPos];
              if (rIdx !== undefined) {
                handleRowHeaderMouseDown(contextMenu.visPos, rIdx, false);
                dragModeRef.current = 'none';
                setIsDraggingUI(false);
              }
              setContextMenu(null);
            }}
          >
            <span>Select Entire Row</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              handleColHeaderMouseDown(contextMenu.colIdx, false);
              dragModeRef.current = 'none';
              setIsDraggingUI(false);
              setContextMenu(null);
            }}
          >
            <span>Select Entire Column</span>
          </button>

          {onDeleteRows && (
            <>
              <div className={!unstyled ? 'sg-context-sep' : undefined} />
              <button
                type="button"
                role="menuitem"
                className={!unstyled ? 'sg-context-item sg-context-item-danger' : undefined}
                onClick={() => {
                  const targetRows =
                    rowsPendingDelete.length > 0
                      ? rowsPendingDelete
                      : normalizedRange
                        ? Array.from(
                            { length: normalizedRange.maxRow - normalizedRange.minRow + 1 },
                            (_, idx) => filteredRowIndices[normalizedRange.minRow + idx],
                          ).filter((v): v is number => v !== undefined)
                        : [];
                  if (targetRows.length > 0) {
                    onDeleteRows(targetRows);
                    setSelectedRows(new Set());
                    setCellRange(null);
                    setSelected(null);
                    setFormulaDraft(null);
                  }
                  setContextMenu(null);
                }}
              >
                <span>
                  Delete{' '}
                  {normalizedRange && normalizedRange.maxRow > normalizedRange.minRow
                    ? `${numberFmt.format(normalizedRange.maxRow - normalizedRange.minRow + 1)} Rows`
                    : 'Row'}
                </span>
              </button>
            </>
          )}

          {(onUndo || onRedo) && (
            <>
              <div className={!unstyled ? 'sg-context-sep' : undefined} />
              {onUndo && (
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canUndo}
                  className={!unstyled ? 'sg-context-item' : undefined}
                  onClick={() => {
                    onUndo();
                    setContextMenu(null);
                  }}
                >
                  <span>Undo</span>
                  <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+Z</span>
                </button>
              )}
              {onRedo && (
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canRedo}
                  className={!unstyled ? 'sg-context-item' : undefined}
                  onClick={() => {
                    onRedo();
                    setContextMenu(null);
                  }}
                >
                  <span>Redo</span>
                  <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+Y</span>
                </button>
              )}
            </>
          )}
        </div>
      )}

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
              title="Undo (Ctrl+Z)"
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
              title="Redo (Ctrl+Y)"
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

      {/* Excel Workbook Shell: Formula Bar + Virtualized Grid + Bottom Sheet Tab / Status Bar */}
      <div className={!unstyled ? 'sg-excel-shell' : undefined}>
        <div className={!unstyled ? 'sg-formula-bar' : undefined}>
          <div
            className={!unstyled ? 'sg-name-box' : undefined}
            title={
              normalizedRange
                ? `${normalizedRange.maxRow - normalizedRange.minRow + 1}R × ${normalizedRange.maxCol - normalizedRange.minCol + 1}C`
                : 'Active cell reference'
            }
          >
            {rangeRefLabel}
          </div>
          <span className={!unstyled ? 'sg-fx-label' : undefined} aria-hidden="true">
            fx
          </span>
          <input
            type="text"
            aria-label="Active cell value"
            placeholder={
              readOnly
                ? 'Read-only cell preview'
                : activeAnchorRowIdx !== undefined
                  ? 'Edit cell value...'
                  : 'Click or drag any cell, row number, or column header...'
            }
            disabled={readOnly || activeAnchorRowIdx === undefined || activeAnchorColIdx === undefined}
            value={formulaDraft ?? activeCellValue}
            className={!unstyled ? 'sg-formula-input' : undefined}
            onChange={(e) => setFormulaDraft(e.target.value)}
            onBlur={() => {
              if (
                formulaDraft !== null &&
                activeAnchorRowIdx !== undefined &&
                activeAnchorColIdx !== undefined
              ) {
                onPatchCell(activeAnchorRowIdx, activeAnchorColIdx, formulaDraft);
                setFormulaDraft(null);
              }
            }}
            onKeyDown={(e) => {
              if (e.key === 'Enter') {
                e.preventDefault();
                if (
                  formulaDraft !== null &&
                  activeAnchorRowIdx !== undefined &&
                  activeAnchorColIdx !== undefined
                ) {
                  onPatchCell(activeAnchorRowIdx, activeAnchorColIdx, formulaDraft);
                  setFormulaDraft(null);
                }
                focusGrid();
              } else if (e.key === 'Escape') {
                e.preventDefault();
                setFormulaDraft(null);
                focusGrid();
              }
            }}
          />
          {activeCellError && (
            <span
              className={!unstyled ? 'sg-formula-error-pill' : undefined}
              title={`[${activeCellError.code}] ${activeCellError.message}`}
            >
              {activeCellError.message}
            </span>
          )}
        </div>

        <div
          ref={tableWrapRef}
          {...slotProps(
            'tableWrap',
            'sg-table-wrap',
            styling,
            cx(isDraggingUI && !unstyled && 'sg-table-wrap-dragging'),
          )}
          style={{
            ...styles?.tableWrap,
            maxHeight: height,
          }}
          tabIndex={0}
          onScroll={handleContainerScroll}
          onKeyDown={handleGridKeyDown}
          onPaste={handleGridPaste}
        >
          <table
            {...slotProps(
              'table',
              'sg-table',
              styling,
              cx(!editing && !unstyled && 'sg-table-no-select'),
            )}
          >
            <thead {...slotProps('thead', 'sg-thead', styling)}>
              {/* Dedicated Excel Column-Letter Bar (A, B, C...) */}
              <tr className={!unstyled ? 'sg-colbar-row' : undefined}>
                {effectiveDeleteRows && (
                  <th
                    className={!unstyled ? 'sg-th sg-colbar-cell sg-checkbox-col sg-sticky-left-0' : undefined}
                    aria-hidden="true"
                  />
                )}
                <th
                  {...slotProps(
                    'th',
                    'sg-th',
                    styling,
                    cx(
                      !unstyled && 'sg-colbar-cell sg-corner-cell',
                      effectiveDeleteRows
                        ? !unstyled && 'sg-sticky-left-checkbox'
                        : !unstyled && 'sg-sticky-left-0',
                      isAllSelected && !unstyled && 'sg-corner-cell-active',
                    ),
                  )}
                  title="Select all cells (Ctrl+A)"
                  onMouseDown={(e) => {
                    if (e.button !== 0) return;
                    e.preventDefault();
                    selectAllFilteredCells();
                  }}
                >
                  <span className={!unstyled ? 'sg-corner-triangle' : undefined} aria-hidden="true" />
                </th>
                {showStatusColumn && (
                  <th
                    className={
                      !unstyled
                        ? cx(
                            'sg-th sg-colbar-cell sg-status-col',
                            effectiveDeleteRows ? 'sg-sticky-status-with-cb' : 'sg-sticky-status-no-cb',
                          )
                        : undefined
                    }
                  >
                    CHECK
                  </th>
                )}

                {headers.map((rawHeader, colIdx) => {
                  const colKey = result.headers.indexToColumnKey.get(colIdx);
                  const colDef = colKey ? result.schema.columns[colKey] : undefined;
                  const display = colDef?.config.label ?? (rawHeader || `Col ${colIdx + 1}`);
                  const colLetter = colIndexToLetter(colIdx);
                  const isColInRange =
                    normalizedRange !== null &&
                    colIdx >= normalizedRange.minCol &&
                    colIdx <= normalizedRange.maxCol;
                  const isFullColSelected =
                    isColInRange &&
                    normalizedRange !== null &&
                    totalFiltered > 0 &&
                    normalizedRange.minRow === 0 &&
                    normalizedRange.maxRow === totalFiltered - 1;
                  const customWidth = colWidths[colIdx];

                  return (
                    <th
                      key={`colbar-${colIdx}`}
                      {...slotProps(
                        'th',
                        'sg-th',
                        styling,
                        cx(
                          !unstyled && 'sg-colbar-cell sg-th-selectable',
                          isColInRange && !unstyled && 'sg-th-active',
                          isFullColSelected && !unstyled && 'sg-th-full-selected',
                        ),
                      )}
                      style={{
                        ...styles?.th,
                        ...(customWidth !== undefined
                          ? { width: customWidth, minWidth: customWidth, maxWidth: customWidth }
                          : undefined),
                      }}
                      title={`Column ${colLetter}: ${display} (click or drag to select column)`}
                      onMouseDown={(e) => {
                        if (e.button !== 0) return;
                        e.preventDefault();
                        setContextMenu(null);
                        handleColHeaderMouseDown(colIdx, e.shiftKey);
                      }}
                      onContextMenu={(e) => {
                        e.preventDefault();
                        const alreadyInCol =
                          normalizedRange !== null &&
                          colIdx >= normalizedRange.minCol &&
                          colIdx <= normalizedRange.maxCol &&
                          normalizedRange.minRow === 0 &&
                          normalizedRange.maxRow === totalFiltered - 1;
                        if (!alreadyInCol) {
                          handleColHeaderMouseDown(colIdx, false);
                        }
                        openContextMenu(e.clientX, e.clientY, 'col', 0, colIdx);
                      }}
                      onMouseEnter={() => {
                        if (dragModeRef.current === 'col') {
                          setCellRange((prev) =>
                            prev ? { ...prev, focusCol: colIdx } : prev,
                          );
                        } else if (dragModeRef.current === 'cell') {
                          setCellRange((prev) =>
                            prev
                              ? { ...prev, focusVisPos: virtualWindow.visibleStart, focusCol: colIdx }
                              : prev,
                          );
                        }
                      }}
                    >
                      <span className={!unstyled ? 'sg-colbar-letter' : undefined}>{colLetter}</span>
                      {!unstyled && (
                        <span
                          className="sg-col-resizer"
                          title="Drag to resize column (double-click to reset)"
                          onMouseDown={(e) => {
                            e.stopPropagation();
                            e.preventDefault();
                            const thEl = e.currentTarget.parentElement;
                            const startWidth = thEl ? thEl.getBoundingClientRect().width : 140;
                            dragModeRef.current = 'resize-col';
                            resizeStateRef.current = {
                              colIdx,
                              startX: e.clientX,
                              startWidth,
                            };
                            setIsDraggingUI(true);
                          }}
                          onDoubleClick={(e) => {
                            e.stopPropagation();
                            setColWidths((prev) => {
                              const next = { ...prev };
                              delete next[colIdx];
                              return next;
                            });
                          }}
                        />
                      )}
                    </th>
                  );
                })}
              </tr>

              {/* Excel Row 1: Column Labels Header Row */}
              <tr className={!unstyled ? 'sg-header-row' : undefined}>
                {effectiveDeleteRows && (
                  <th className={!unstyled ? 'sg-th sg-header-cell sg-checkbox-col sg-sticky-left-0' : undefined}>
                    <input
                      type="checkbox"
                      aria-label="Select all rows"
                      className={!unstyled ? 'sg-checkbox' : undefined}
                      checked={allFilteredChecked}
                      onChange={toggleAllFilteredRows}
                    />
                  </th>
                )}
                <th
                  className={
                    !unstyled
                      ? cx(
                          'sg-th sg-td-rownum sg-rownum-header',
                          effectiveDeleteRows ? 'sg-sticky-left-checkbox' : 'sg-sticky-left-0',
                        )
                      : undefined
                  }
                  title="Excel row 1 (header row)"
                >
                  1
                </th>
                {showStatusColumn && (
                  <th
                    className={
                      !unstyled
                        ? cx(
                            'sg-th sg-header-cell sg-status-col',
                            effectiveDeleteRows ? 'sg-sticky-status-with-cb' : 'sg-sticky-status-no-cb',
                          )
                        : undefined
                    }
                  >
                    Status
                  </th>
                )}

                {headers.map((rawHeader, colIdx) => {
                  const colKey = result.headers.indexToColumnKey.get(colIdx);
                  const colDef = colKey ? result.schema.columns[colKey] : undefined;
                  const display = colDef?.config.label ?? (rawHeader || `Col ${colIdx + 1}`);
                  const customWidth = colWidths[colIdx];
                  const kindLabel = colDef?.config.kind;

                  return (
                    <th
                      key={`hdr-${colIdx}`}
                      className={!unstyled ? 'sg-th sg-header-cell' : undefined}
                      style={{
                        ...styles?.th,
                        ...(customWidth !== undefined
                          ? { width: customWidth, minWidth: customWidth, maxWidth: customWidth }
                          : undefined),
                      }}
                      title={display}
                      onMouseDown={(e) => {
                        if (e.button !== 0) return;
                        e.preventDefault();
                        setContextMenu(null);
                        handleColHeaderMouseDown(colIdx, e.shiftKey);
                      }}
                    >
                      <div className={!unstyled ? 'sg-header-cell-inner' : undefined}>
                        <span className={!unstyled ? 'sg-col-title' : undefined}>
                          {display}
                          {colDef?.config.required ? ' *' : ''}
                        </span>
                        {showTypeBadges && kindLabel && !unstyled && (
                          <span className="sg-col-type-badge">
                            {kindLabel === 'integer'
                              ? 'int'
                              : kindLabel === 'number'
                                ? 'num'
                                : kindLabel === 'boolean'
                                  ? 'bool'
                                  : kindLabel}
                          </span>
                        )}
                      </div>
                    </th>
                  );
                })}
              </tr>
            </thead>

            <tbody>
              {totalFiltered === 0 ? (
                <tr>
                  <td
                    colSpan={totalColSpan}
                    style={{ padding: 28, textAlign: 'center', opacity: 0.7 }}
                  >
                    {filterMode === 'errors'
                      ? 'No validation errors found.'
                      : 'No rows match your filter.'}
                  </td>
                </tr>
              ) : (
                <>
                  {virtualWindow.topSpacerHeight > 0 && (
                    <tr aria-hidden="true" className={!unstyled ? 'sg-spacer-row' : undefined}>
                      <td
                        colSpan={totalColSpan}
                        style={{ height: virtualWindow.topSpacerHeight, padding: 0, border: 0 }}
                      />
                    </tr>
                  )}

                  {renderedPositions.map(({ visPos, rowIndex }) => {
                    const row = result.matrix[rowIndex] ?? [];
                    const rowErrors = result.errors.get(rowIndex);
                    const isRowChecked = selectedRows.has(rowIndex);
                    const isRowInRange =
                      normalizedRange !== null &&
                      visPos >= normalizedRange.minRow &&
                      visPos <= normalizedRange.maxRow;
                    const isFullRowSelected =
                      isRowInRange &&
                      normalizedRange !== null &&
                      colCount > 0 &&
                      normalizedRange.minCol === 0 &&
                      normalizedRange.maxCol === colCount - 1;

                    return (
                      <tr
                        key={rowIndex}
                        {...slotProps(
                          'tr',
                          'sg-tr',
                          styling,
                          cx(isRowChecked && !unstyled && 'sg-tr-selected'),
                        )}
                        style={{ ...styles?.tr, height: rowHeight }}
                      >
                        {effectiveDeleteRows && (
                          <td className={!unstyled ? 'sg-td sg-checkbox-col sg-sticky-left-0' : undefined}>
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
                          className={
                            !unstyled
                              ? cx(
                                  'sg-td sg-td-rownum',
                                  effectiveDeleteRows ? 'sg-sticky-left-checkbox' : 'sg-sticky-left-0',
                                  isRowInRange && 'sg-rownum-active',
                                  isFullRowSelected && 'sg-rownum-full-selected',
                                )
                              : undefined
                          }
                          title={`Excel row ${rowIndex + 2} (click or drag to select row)`}
                          onMouseDown={(e) => {
                            if (e.button !== 0) return;
                            e.preventDefault();
                            setContextMenu(null);
                            handleRowHeaderMouseDown(visPos, rowIndex, e.shiftKey);
                          }}
                          onContextMenu={(e) => {
                            e.preventDefault();
                            const alreadyInRow =
                              normalizedRange !== null &&
                              visPos >= normalizedRange.minRow &&
                              visPos <= normalizedRange.maxRow &&
                              normalizedRange.minCol === 0 &&
                              normalizedRange.maxCol === colCount - 1;
                            if (!alreadyInRow) {
                              handleRowHeaderMouseDown(visPos, rowIndex, false);
                            }
                            openContextMenu(e.clientX, e.clientY, 'row', visPos, 0);
                          }}
                          onMouseEnter={() => {
                            if (dragModeRef.current === 'row') {
                              setCellRange((prev) =>
                                prev ? { ...prev, focusVisPos: visPos } : prev,
                              );
                            } else if (dragModeRef.current === 'cell') {
                              setCellRange((prev) =>
                                prev ? { ...prev, focusVisPos: visPos, focusCol: 0 } : prev,
                              );
                            }
                          }}
                        >
                          {rowIndex + 2}
                        </td>
                        {showStatusColumn && (() => {
                          const rowErrCount = rowErrors ? Object.keys(rowErrors).length : 0;
                          return (
                            <td
                              className={
                                !unstyled
                                  ? cx(
                                      'sg-td sg-status-col',
                                      effectiveDeleteRows
                                        ? 'sg-sticky-status-with-cb'
                                        : 'sg-sticky-status-no-cb',
                                    )
                                  : undefined
                              }
                            >
                              <span
                                className={
                                  !unstyled
                                    ? cx(
                                        'sg-row-pill',
                                        rowErrCount > 0 ? 'sg-row-pill-err' : 'sg-row-pill-ok',
                                      )
                                    : undefined
                                }
                              >
                                {rowErrCount > 0 ? `${rowErrCount} err` : 'Valid'}
                              </span>
                            </td>
                          );
                        })()}

                        {headers.map((_, colIdx) => {
                          const cellErr = rowErrors?.[colIdx];
                          const isAnchorCell =
                            cellRange !== null
                              ? cellRange.anchorVisPos === visPos && cellRange.anchorCol === colIdx
                              : selected?.rowIndex === rowIndex && selected?.colIndex === colIdx;
                          const isInRange =
                            normalizedRange !== null &&
                            visPos >= normalizedRange.minRow &&
                            visPos <= normalizedRange.maxRow &&
                            colIdx >= normalizedRange.minCol &&
                            colIdx <= normalizedRange.maxCol;

                          const isRangeTop = isInRange && visPos === normalizedRange.minRow;
                          const isRangeBottom = isInRange && visPos === normalizedRange.maxRow;
                          const isRangeLeft = isInRange && colIdx === normalizedRange.minCol;
                          const isRangeRight = isInRange && colIdx === normalizedRange.maxCol;

                          const isFillPreviewCell =
                            fillPreview !== null &&
                            visPos >= fillPreview.minRow &&
                            visPos <= fillPreview.maxRow &&
                            colIdx >= fillPreview.minCol &&
                            colIdx <= fillPreview.maxCol;

                          const isFillHandleCorner =
                            normalizedRange !== null &&
                            visPos === normalizedRange.maxRow &&
                            colIdx === normalizedRange.maxCol;

                          const isEditingCell =
                            editing?.rowIndex === rowIndex && editing?.colIndex === colIdx;
                          const value = row[colIdx] ?? '';
                          const colKey = result.headers.indexToColumnKey.get(colIdx);
                          const colMeta = colKey ? result.schema.columns[colKey]?.config : undefined;
                          const enumValues =
                            colMeta?.kind === 'enum' && colMeta.values ? colMeta.values : undefined;
                          const customWidth = colWidths[colIdx];

                          return (
                            <td
                              key={colIdx}
                              {...slotProps(
                                'td',
                                'sg-td',
                                styling,
                                cx(
                                  !unstyled && 'sg-td-cell',
                                  cellErr && !unstyled && 'sg-cell-error',
                                  cellErr && classNames?.errorCell,
                                  isInRange && !isAnchorCell && !unstyled && 'sg-cell-in-range',
                                  isAnchorCell && !isEditingCell && !unstyled && 'sg-cell-anchor',
                                  // While editing, the cell renders a single focus ring via
                                  // `sg-cell-editing`; suppress range edges to avoid a double border.
                                  isEditingCell && !unstyled && 'sg-cell-editing',
                                  isRangeTop && !isEditingCell && !unstyled && 'sg-range-top',
                                  isRangeBottom && !isEditingCell && !unstyled && 'sg-range-bottom',
                                  isRangeLeft && !isEditingCell && !unstyled && 'sg-range-left',
                                  isRangeRight && !isEditingCell && !unstyled && 'sg-range-right',
                                  isFillPreviewCell && !unstyled && 'sg-cell-fill-preview',
                                ),
                              )}
                              style={{
                                ...styles?.td,
                                ...(customWidth !== undefined
                                  ? { width: customWidth, minWidth: customWidth, maxWidth: customWidth }
                                  : undefined),
                              }}
                              data-invalid={cellErr ? 'true' : 'false'}
                              title={cellErr ? `[${cellErr.code}] ${cellErr.message}` : value}
                              onMouseDown={(e) => {
                                if (e.button !== 0 || isEditingCell) return;
                                e.preventDefault();
                                setContextMenu(null);
                                if (editing) {
                                  commitEdit();
                                }
                                setSelected({ rowIndex, colIndex: colIdx });
                                setFormulaDraft(null);
                                focusGrid();

                                if (e.shiftKey && cellRange) {
                                  setCellRange({
                                    ...cellRange,
                                    focusVisPos: visPos,
                                    focusCol: colIdx,
                                  });
                                } else {
                                  dragModeRef.current = 'cell';
                                  setIsDraggingUI(true);
                                  setCellRange({
                                    anchorVisPos: visPos,
                                    anchorCol: colIdx,
                                    focusVisPos: visPos,
                                    focusCol: colIdx,
                                  });
                                }
                              }}
                              onContextMenu={(e) => {
                                e.preventDefault();
                                const insideActiveRange =
                                  normalizedRange !== null &&
                                  visPos >= normalizedRange.minRow &&
                                  visPos <= normalizedRange.maxRow &&
                                  colIdx >= normalizedRange.minCol &&
                                  colIdx <= normalizedRange.maxCol;
                                if (!insideActiveRange) {
                                  setSelected({ rowIndex, colIndex: colIdx });
                                  setCellRange({
                                    anchorVisPos: visPos,
                                    anchorCol: colIdx,
                                    focusVisPos: visPos,
                                    focusCol: colIdx,
                                  });
                                  setFormulaDraft(null);
                                }
                                openContextMenu(e.clientX, e.clientY, 'cell', visPos, colIdx);
                              }}
                              onMouseEnter={() => {
                                if (dragModeRef.current === 'cell') {
                                  setCellRange((prev) =>
                                    prev
                                      ? { ...prev, focusVisPos: visPos, focusCol: colIdx }
                                      : prev,
                                  );
                                } else if (dragModeRef.current === 'row') {
                                  setCellRange((prev) =>
                                    prev ? { ...prev, focusVisPos: visPos } : prev,
                                  );
                                } else if (dragModeRef.current === 'col') {
                                  setCellRange((prev) =>
                                    prev ? { ...prev, focusCol: colIdx } : prev,
                                  );
                                } else if (dragModeRef.current === 'fill' && normalizedRange) {
                                  setFillPreview(computeFillPreview(normalizedRange, visPos, colIdx));
                                }
                              }}
                              onDoubleClick={() => {
                                if (!readOnly && !isEditingCell) {
                                  setEditing({ rowIndex, colIndex: colIdx, draft: value });
                                }
                              }}
                            >
                              {isEditingCell ? (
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
                                      focusGrid();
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
                                    onBlur={() => commitEdit()}
                                    onKeyDown={(e) => {
                                      if (e.key === 'Enter') {
                                        e.preventDefault();
                                        commitEdit(e.shiftKey ? 'up' : 'down');
                                      } else if (e.key === 'Tab') {
                                        e.preventDefault();
                                        commitEdit(e.shiftKey ? 'left' : 'right');
                                      } else if (e.key === 'Escape') {
                                        e.preventDefault();
                                        setEditing(null);
                                        focusGrid();
                                      }
                                    }}
                                  />
                                )
                              ) : (
                                <>
                                  <span className={!unstyled ? 'sg-cell-text' : undefined}>{value}</span>
                                  {!readOnly && isFillHandleCorner && !unstyled && (
                                    <span
                                      className="sg-fill-handle"
                                      title="Drag to fill cells (double-click to fill down)"
                                      onMouseDown={(e) => {
                                        e.stopPropagation();
                                        e.preventDefault();
                                        dragModeRef.current = 'fill';
                                        setIsDraggingUI(true);
                                      }}
                                      onDoubleClick={(e) => {
                                        e.stopPropagation();
                                        handleFillHandleDoubleClick();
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
                  })}

                  {virtualWindow.bottomSpacerHeight > 0 && (
                    <tr aria-hidden="true" className={!unstyled ? 'sg-spacer-row' : undefined}>
                      <td
                        colSpan={totalColSpan}
                        style={{ height: virtualWindow.bottomSpacerHeight, padding: 0, border: 0 }}
                      />
                    </tr>
                  )}
                </>
              )}
            </tbody>
          </table>
        </div>

        {/* Excel Bottom Sheet Tab & Live Status Bar (replaces pagination) */}
        <div {...slotProps('pagination', 'sg-sheet-footer', styling)}>
          <div className={!unstyled ? 'sg-sheet-footer-left' : undefined}>
            <span className={!unstyled ? 'sg-sheet-tab' : undefined}>
              {result.schema.sheetName}
            </span>
            <span className={!unstyled ? 'sg-viewport-meta' : undefined}>
              {totalFiltered === 0
                ? '0 rows'
                : `Rows ${numberFmt.format(virtualWindow.visibleStart + 1)}–${numberFmt.format(
                    virtualWindow.visibleEnd + 1,
                  )} of ${numberFmt.format(totalFiltered)}`}
            </span>

            {totalFiltered > 25 && (
              <form
                className={!unstyled ? 'sg-jump-form' : undefined}
                onSubmit={(e) => {
                  e.preventDefault();
                  const parsed = Number.parseInt(jumpRowInput, 10);
                  if (Number.isFinite(parsed) && parsed >= 1 && parsed <= totalFiltered) {
                    const targetPos = parsed - 1;
                    selectSingleCell(targetPos, 0);
                    scrollRowPosIntoView(targetPos, 'center');
                    setJumpRowInput('');
                    focusGrid();
                  }
                }}
              >
                <label className={!unstyled ? 'sg-jump-label' : undefined}>
                  Go to row
                  <input
                    type="number"
                    min={1}
                    max={totalFiltered}
                    placeholder={`1–${totalFiltered}`}
                    value={jumpRowInput}
                    className={!unstyled ? 'sg-jump-input' : undefined}
                    onChange={(e) => setJumpRowInput(e.target.value)}
                  />
                </label>
              </form>
            )}
          </div>

          <div className={!unstyled ? 'sg-status-metrics' : undefined}>
            {normalizedRange && selectedCellCount > 1 && (
              <span className={!unstyled ? 'sg-status-chip' : undefined}>
                <strong>{rangeRefLabel}</strong> (
                {normalizedRange.maxRow - normalizedRange.minRow + 1}R ×{' '}
                {normalizedRange.maxCol - normalizedRange.minCol + 1}C)
              </span>
            )}
            {selectionStats && selectionStats.selectedCount > 1 && (
              <>
                <span>
                  Count: <strong>{numberFmt.format(selectionStats.nonEmptyCount)}</strong>
                </span>
                {selectionStats.numericCount > 0 && (
                  <>
                    <span>
                      Sum: <strong>{decimalFmt.format(selectionStats.sum)}</strong>
                    </span>
                    <span>
                      Avg: <strong>{decimalFmt.format(selectionStats.average)}</strong>
                    </span>
                    <span>
                      Min: <strong>{decimalFmt.format(selectionStats.min)}</strong>
                    </span>
                    <span>
                      Max: <strong>{decimalFmt.format(selectionStats.max)}</strong>
                    </span>
                  </>
                )}
              </>
            )}
            {selectedCellCount <= 1 && (
              <span className={!unstyled ? 'sg-ready-badge' : undefined}>
                {result.isValid ? 'Ready' : `${numberFmt.format(result.errorCellCount)} errors`}
              </span>
            )}
          </div>
        </div>
      </div>

      {contextMenu && (
        <div
          role="menu"
          aria-label="Spreadsheet cell actions"
          className={!unstyled ? 'sg-context-menu' : undefined}
          data-sg-theme={theme}
          style={{ left: contextMenu.x, top: contextMenu.y }}
          onMouseDown={(e) => e.stopPropagation()}
          onContextMenu={(e) => e.preventDefault()}
        >
          <div className={!unstyled ? 'sg-context-header' : undefined}>
            <span>{rangeRefLabel}</span>
            {selectedCellCount > 1 && (
              <span className={!unstyled ? 'sg-context-badge' : undefined}>
                {numberFmt.format(selectedCellCount)} cells
              </span>
            )}
          </div>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              void copySelectionToClipboard();
              clearSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Cut</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+X</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              void copySelectionToClipboard();
              setContextMenu(null);
            }}
          >
            <span>Copy</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+C</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              setContextMenu(null);
              if (typeof navigator !== 'undefined' && navigator.clipboard?.readText) {
                void navigator.clipboard.readText().then((txt) => {
                  if (txt) pasteTsvText(txt);
                }).catch(() => undefined);
              }
            }}
          >
            <span>Paste</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+V</span>
          </button>

          <div className={!unstyled ? 'sg-context-sep' : undefined} />

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              const targetRowIdx = filteredRowIndices[contextMenu.visPos];
              if (targetRowIdx !== undefined) {
                setEditing({
                  rowIndex: targetRowIdx,
                  colIndex: contextMenu.colIdx,
                  draft: result.matrix[targetRowIdx]?.[contextMenu.colIdx] ?? '',
                });
              }
              setContextMenu(null);
            }}
          >
            <span>Edit Cell</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>F2</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              clearSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Clear Contents</span>
            <span className={!unstyled ? 'sg-context-kbd' : undefined}>Del</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              trimSelectedRange();
              setContextMenu(null);
            }}
          >
            <span>Trim Whitespace</span>
          </button>

          {normalizedRange && normalizedRange.maxRow > normalizedRange.minRow && (
            <button
              type="button"
              role="menuitem"
              className={!unstyled ? 'sg-context-item' : undefined}
              onClick={() => {
                fillDownSelection();
                setContextMenu(null);
              }}
            >
              <span>Fill Down</span>
              <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+D</span>
            </button>
          )}

          {normalizedRange && normalizedRange.maxCol > normalizedRange.minCol && (
            <button
              type="button"
              role="menuitem"
              className={!unstyled ? 'sg-context-item' : undefined}
              onClick={() => {
                fillRightSelection();
                setContextMenu(null);
              }}
            >
              <span>Fill Right</span>
              <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+R</span>
            </button>
          )}

          <div className={!unstyled ? 'sg-context-sep' : undefined} />

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              const rIdx = filteredRowIndices[contextMenu.visPos];
              if (rIdx !== undefined) {
                handleRowHeaderMouseDown(contextMenu.visPos, rIdx, false);
                dragModeRef.current = 'none';
                setIsDraggingUI(false);
              }
              setContextMenu(null);
            }}
          >
            <span>Select Entire Row</span>
          </button>

          <button
            type="button"
            role="menuitem"
            className={!unstyled ? 'sg-context-item' : undefined}
            onClick={() => {
              handleColHeaderMouseDown(contextMenu.colIdx, false);
              dragModeRef.current = 'none';
              setIsDraggingUI(false);
              setContextMenu(null);
            }}
          >
            <span>Select Entire Column</span>
          </button>

          {onDeleteRows && (
            <>
              <div className={!unstyled ? 'sg-context-sep' : undefined} />
              <button
                type="button"
                role="menuitem"
                className={!unstyled ? 'sg-context-item sg-context-item-danger' : undefined}
                onClick={() => {
                  const targetRows =
                    rowsPendingDelete.length > 0
                      ? rowsPendingDelete
                      : normalizedRange
                        ? Array.from(
                            { length: normalizedRange.maxRow - normalizedRange.minRow + 1 },
                            (_, idx) => filteredRowIndices[normalizedRange.minRow + idx],
                          ).filter((v): v is number => v !== undefined)
                        : [];
                  if (targetRows.length > 0) {
                    onDeleteRows(targetRows);
                    setSelectedRows(new Set());
                    setCellRange(null);
                    setSelected(null);
                    setFormulaDraft(null);
                  }
                  setContextMenu(null);
                }}
              >
                <span>
                  Delete{' '}
                  {normalizedRange && normalizedRange.maxRow > normalizedRange.minRow
                    ? `${numberFmt.format(normalizedRange.maxRow - normalizedRange.minRow + 1)} Rows`
                    : 'Row'}
                </span>
              </button>
            </>
          )}

          {(onUndo || onRedo) && (
            <>
              <div className={!unstyled ? 'sg-context-sep' : undefined} />
              {onUndo && (
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canUndo}
                  className={!unstyled ? 'sg-context-item' : undefined}
                  onClick={() => {
                    onUndo();
                    setContextMenu(null);
                  }}
                >
                  <span>Undo</span>
                  <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+Z</span>
                </button>
              )}
              {onRedo && (
                <button
                  type="button"
                  role="menuitem"
                  disabled={!canRedo}
                  className={!unstyled ? 'sg-context-item' : undefined}
                  onClick={() => {
                    onRedo();
                    setContextMenu(null);
                  }}
                >
                  <span>Redo</span>
                  <span className={!unstyled ? 'sg-context-kbd' : undefined}>Ctrl+Y</span>
                </button>
              )}
            </>
          )}
        </div>
      )}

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
