/**
 * Pure spreadsheet calculation and clipboard utilities for `SheetGrid`.
 *
 * Keeps Excel coordinate math (A1 notation), rectangular range normalization,
 * 4-directional auto-fill resolution, TSV clipboard serialization/parsing, and
 * status-bar numeric aggregations decoupled from React state so they can be
 * unit-tested deterministically and reused without unnecessary re-renders.
 */

export interface CellRange {
  anchorVisPos: number;
  anchorCol: number;
  focusVisPos: number;
  focusCol: number;
}

export interface NormalizedRange {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
}

export interface FillPreviewBounds {
  minRow: number;
  maxRow: number;
  minCol: number;
  maxCol: number;
  direction: 'down' | 'up' | 'right' | 'left';
}

export interface SelectionStats {
  selectedCount: number;
  nonEmptyCount: number;
  numericCount: number;
  sum: number;
  average: number;
  min: number;
  max: number;
}

export interface VirtualWindow {
  /** Total pixel height of the virtualized tbody (capped safely below browser limits). */
  virtualHeight: number;
  /** First rendered row index (inclusive, including top overscan). */
  startIndex: number;
  /** Last rendered row index (exclusive, including bottom overscan). */
  endIndex: number;
  /** First truly visible row index (excluding overscan), for status bar display. */
  visibleStart: number;
  /** Last truly visible row index (inclusive, excluding overscan), for status bar display. */
  visibleEnd: number;
  /** Pixel height of the top spacer row above `startIndex`. */
  topSpacerHeight: number;
  /** Pixel height of the bottom spacer row below `endIndex`. */
  bottomSpacerHeight: number;
}

/**
 * Browser-safe maximum scroll height (10M px). Firefox caps CSS heights near ~17.8M px
 * and Chrome near ~33.5M px; scaling above 10M px lets SheetGrid smoothly scroll
 * 1,000,000+ rows without browser scrollbar collapse or clipping.
 */
export const MAX_VIRTUAL_SCROLL_HEIGHT = 10_000_000;

/**
 * Computes the virtualized row slice and spacer heights for a given `scrollTop`,
 * supporting 1 to 5,000,000+ rows at constant O(1) DOM node count (~30–40 `<tr>`s).
 */
export function computeVirtualWindow(
  totalRows: number,
  rowHeight: number,
  viewportHeight: number,
  scrollTop: number,
  overscan = 8,
): VirtualWindow {
  if (totalRows <= 0) {
    return {
      virtualHeight: 0,
      startIndex: 0,
      endIndex: 0,
      visibleStart: 0,
      visibleEnd: 0,
      topSpacerHeight: 0,
      bottomSpacerHeight: 0,
    };
  }

  const safeViewport = Math.max(rowHeight, viewportHeight);
  const rawTotalHeight = totalRows * rowHeight;
  const virtualHeight = Math.min(rawTotalHeight, MAX_VIRTUAL_SCROLL_HEIGHT);
  const visibleRowCount = Math.max(1, Math.ceil(safeViewport / rowHeight));
  const maxStart = Math.max(0, totalRows - visibleRowCount);

  let visibleStart: number;
  if (rawTotalHeight <= MAX_VIRTUAL_SCROLL_HEIGHT) {
    visibleStart = Math.min(maxStart, Math.max(0, Math.floor(scrollTop / rowHeight)));
  } else {
    const maxScrollTop = Math.max(1, virtualHeight - safeViewport);
    const ratio = Math.min(1, Math.max(0, scrollTop / maxScrollTop));
    visibleStart = Math.min(maxStart, Math.floor(ratio * maxStart));
  }

  const visibleEnd = Math.min(totalRows - 1, visibleStart + visibleRowCount - 1);
  const startIndex = Math.max(0, visibleStart - overscan);
  const endIndex = Math.min(totalRows, visibleEnd + 1 + overscan);
  const renderedHeight = (endIndex - startIndex) * rowHeight;

  let topSpacerHeight: number;
  if (rawTotalHeight <= MAX_VIRTUAL_SCROLL_HEIGHT) {
    topSpacerHeight = startIndex * rowHeight;
  } else {
    const remainingSpace = Math.max(0, virtualHeight - renderedHeight);
    const ratio = maxStart > 0 ? startIndex / Math.max(1, totalRows - (endIndex - startIndex)) : 0;
    topSpacerHeight = Math.round(remainingSpace * Math.min(1, Math.max(0, ratio)));
  }

  const bottomSpacerHeight = Math.max(0, virtualHeight - topSpacerHeight - renderedHeight);

  return {
    virtualHeight,
    startIndex,
    endIndex,
    visibleStart,
    visibleEnd,
    topSpacerHeight,
    bottomSpacerHeight,
  };
}

/**
 * Computes the exact `scrollTop` needed to bring a target row index into view,
 * accounting for scaled scrollbars when `totalRows * rowHeight > MAX_VIRTUAL_SCROLL_HEIGHT`.
 */
export function computeScrollTopForRow(
  rowPos: number,
  totalRows: number,
  rowHeight: number,
  viewportHeight: number,
): number {
  if (totalRows <= 0) return 0;
  const clamped = Math.max(0, Math.min(totalRows - 1, rowPos));
  const rawTotalHeight = totalRows * rowHeight;
  if (rawTotalHeight <= MAX_VIRTUAL_SCROLL_HEIGHT) {
    return clamped * rowHeight;
  }
  const safeViewport = Math.max(rowHeight, viewportHeight);
  const visibleRowCount = Math.max(1, Math.ceil(safeViewport / rowHeight));
  const maxStart = Math.max(1, totalRows - visibleRowCount);
  const maxScrollTop = Math.max(1, MAX_VIRTUAL_SCROLL_HEIGHT - safeViewport);
  return Math.round((Math.min(clamped, maxStart) / maxStart) * maxScrollTop);
}

/**
 * Converts a 0-based column index into an Excel column letter (`0 -> A`, `25 -> Z`, `26 -> AA`).
 */
export function colIndexToLetter(colIndex: number): string {
  let index = colIndex;
  let letters = '';
  while (index >= 0) {
    letters = String.fromCharCode((index % 26) + 65) + letters;
    index = Math.floor(index / 26) - 1;
  }
  return letters || 'A';
}

/**
 * Normalizes an anchor/focus `CellRange` into ordered `[min, max]` row and column bounds.
 */
export function normalizeRange(range: CellRange | null): NormalizedRange | null {
  if (!range) return null;
  return {
    minRow: Math.min(range.anchorVisPos, range.focusVisPos),
    maxRow: Math.max(range.anchorVisPos, range.focusVisPos),
    minCol: Math.min(range.anchorCol, range.focusCol),
    maxCol: Math.max(range.anchorCol, range.focusCol),
  };
}

/**
 * Formats an active range in Excel A1 reference notation (e.g., `B4` or `B4:D8`),
 * mapping visible page positions back to their 1-based Excel row numbers (`rowIndex + 2`
 * accounting for the header row).
 */
export function formatRangeRef(
  range: NormalizedRange | null,
  visibleRowIndices: readonly number[],
): string {
  if (!range || visibleRowIndices.length === 0) return '—';
  const startRowIdx = visibleRowIndices[range.minRow];
  const endRowIdx = visibleRowIndices[range.maxRow];
  if (startRowIdx === undefined || endRowIdx === undefined) return '—';

  const startRef = `${colIndexToLetter(range.minCol)}${startRowIdx + 2}`;
  if (range.minRow === range.maxRow && range.minCol === range.maxCol) {
    return startRef;
  }
  const endRef = `${colIndexToLetter(range.maxCol)}${endRowIdx + 2}`;
  return `${startRef}:${endRef}`;
}

/**
 * Resolves the dominant 4-way fill preview region when dragging the Excel fill handle
 * from `source` to `(targetVisPos, targetCol)`. Excel restricts a single fill drag
 * to either the vertical axis or horizontal axis based on whichever delta is larger.
 */
export function computeFillPreview(
  source: NormalizedRange,
  targetVisPos: number,
  targetCol: number,
): FillPreviewBounds | null {
  const downDelta = targetVisPos > source.maxRow ? targetVisPos - source.maxRow : 0;
  const upDelta = targetVisPos < source.minRow ? source.minRow - targetVisPos : 0;
  const rightDelta = targetCol > source.maxCol ? targetCol - source.maxCol : 0;
  const leftDelta = targetCol < source.minCol ? source.minCol - targetCol : 0;

  const verticalDelta = Math.max(downDelta, upDelta);
  const horizontalDelta = Math.max(rightDelta, leftDelta);

  if (verticalDelta === 0 && horizontalDelta === 0) {
    return null;
  }

  if (verticalDelta >= horizontalDelta) {
    if (downDelta > 0) {
      return {
        minRow: source.maxRow + 1,
        maxRow: targetVisPos,
        minCol: source.minCol,
        maxCol: source.maxCol,
        direction: 'down',
      };
    }
    return {
      minRow: targetVisPos,
      maxRow: source.minRow - 1,
      minCol: source.minCol,
      maxCol: source.maxCol,
      direction: 'up',
    };
  }

  if (rightDelta > 0) {
    return {
      minRow: source.minRow,
      maxRow: source.maxRow,
      minCol: source.maxCol + 1,
      maxCol: targetCol,
      direction: 'right',
    };
  }
  return {
    minRow: source.minRow,
    maxRow: source.maxRow,
    minCol: targetCol,
    maxCol: source.minCol - 1,
    direction: 'left',
  };
}

/**
 * Serializes a selected rectangular range into Excel/Google Sheets compatible TSV text.
 * Fields containing tabs, newlines, or double quotes are RFC-4180 quoted.
 */
export function serializeRangeToTsv(
  range: NormalizedRange,
  visibleRowIndices: readonly number[],
  matrix: readonly (readonly string[])[],
): string {
  const lines: string[] = [];
  for (let visPos = range.minRow; visPos <= range.maxRow; visPos++) {
    const rowIdx = visibleRowIndices[visPos];
    if (rowIdx === undefined) continue;
    const row = matrix[rowIdx] ?? [];
    const cols: string[] = [];
    for (let colIdx = range.minCol; colIdx <= range.maxCol; colIdx++) {
      const raw = row[colIdx] ?? '';
      if (/[\t\r\n"]/.test(raw)) {
        cols.push(`"${raw.replace(/"/g, '""')}"`);
      } else {
        cols.push(raw);
      }
    }
    lines.push(cols.join('\t'));
  }
  return lines.join('\n');
}

/**
 * Parses clipboard TSV text (as copied from Microsoft Excel, Google Sheets, or SheetGrid)
 * into a 2D `string[][]` grid. Handles Windows (`\r\n`), Unix (`\n`), and quoted cells
 * with embedded newlines or tabs.
 */
export function parseClipboardTsv(text: string): string[][] {
  if (text.length === 0) return [];
  // Strip a single trailing newline that Excel appends on copy.
  const cleaned = text.replace(/\r?\n$/, '');
  const rows: string[][] = [];
  let currentRow: string[] = [];
  let currentCell = '';
  let inQuotes = false;

  for (let i = 0; i < cleaned.length; i++) {
    const ch = cleaned[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (cleaned[i + 1] === '"') {
          currentCell += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        currentCell += ch;
      }
    } else if (ch === '"' && currentCell.length === 0) {
      inQuotes = true;
    } else if (ch === '\t') {
      currentRow.push(currentCell);
      currentCell = '';
    } else if (ch === '\r') {
      if (cleaned[i + 1] === '\n') i++;
      currentRow.push(currentCell);
      rows.push(currentRow);
      currentRow = [];
      currentCell = '';
    } else if (ch === '\n') {
      currentRow.push(currentCell);
      rows.push(currentRow);
      currentRow = [];
      currentCell = '';
    } else {
      currentCell += ch;
    }
  }

  currentRow.push(currentCell);
  rows.push(currentRow);
  return rows;
}

/**
 * Computes live Excel-style status-bar aggregations (`Count`, `Sum`, `Average`, `Min`, `Max`)
 * across the currently selected cell range. Strips thousand-separator commas before parsing
 * numbers so formatted currency/numeric cells aggregate cleanly.
 */
export function computeSelectionStats(
  range: NormalizedRange | null,
  visibleRowIndices: readonly number[],
  matrix: readonly (readonly string[])[],
): SelectionStats | null {
  if (!range) return null;

  let selectedCount = 0;
  let nonEmptyCount = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Number.POSITIVE_INFINITY;
  let max = Number.NEGATIVE_INFINITY;

  for (let visPos = range.minRow; visPos <= range.maxRow; visPos++) {
    const rowIdx = visibleRowIndices[visPos];
    if (rowIdx === undefined) continue;
    const row = matrix[rowIdx] ?? [];
    for (let colIdx = range.minCol; colIdx <= range.maxCol; colIdx++) {
      selectedCount++;
      const raw = (row[colIdx] ?? '').trim();
      if (raw.length === 0) continue;
      nonEmptyCount++;

      // Parse plain or comma-formatted numbers (ignoring percentages/currencies with text).
      const normalizedNum = raw.replace(/,/g, '');
      if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(normalizedNum)) {
        const parsed = Number(normalizedNum);
        if (Number.isFinite(parsed)) {
          numericCount++;
          sum += parsed;
          if (parsed < min) min = parsed;
          if (parsed > max) max = parsed;
        }
      }
    }
  }

  return {
    selectedCount,
    nonEmptyCount,
    numericCount,
    sum,
    average: numericCount > 0 ? sum / numericCount : 0,
    min: numericCount > 0 ? min : 0,
    max: numericCount > 0 ? max : 0,
  };
}
