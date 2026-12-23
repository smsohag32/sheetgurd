/**
 * Unit tests for `SheetGrid` Excel coordinate, range, 4-way fill, TSV clipboard,
 * and status-bar numeric aggregation helpers.
 */

import { describe, expect, it } from 'vitest';
import {
  colIndexToLetter,
  computeFillPreview,
  computeScrollTopForRow,
  computeSelectionStats,
  computeVirtualWindow,
  formatRangeRef,
  MAX_VIRTUAL_SCROLL_HEIGHT,
  normalizeRange,
  parseClipboardTsv,
  serializeRangeToTsv,
} from '../../src/ui/gridUtils.js';

describe('gridUtils (Excel editor helpers)', () => {
  it('converts 0-based column indices to Excel column letters', () => {
    expect(colIndexToLetter(0)).toBe('A');
    expect(colIndexToLetter(25)).toBe('Z');
    expect(colIndexToLetter(26)).toBe('AA');
    expect(colIndexToLetter(27)).toBe('AB');
    expect(colIndexToLetter(701)).toBe('ZZ');
    expect(colIndexToLetter(702)).toBe('AAA');
  });

  it('normalizes reversed drag ranges and formats A1 references', () => {
    const normalized = normalizeRange({
      anchorVisPos: 4,
      anchorCol: 3,
      focusVisPos: 1,
      focusCol: 1,
    });
    expect(normalized).toEqual({ minRow: 1, maxRow: 4, minCol: 1, maxCol: 3 });

    const visibleRowIndices = [0, 1, 2, 3, 4];
    expect(formatRangeRef(normalized, visibleRowIndices)).toBe('B3:D6');
    expect(
      formatRangeRef({ minRow: 0, maxRow: 0, minCol: 0, maxCol: 0 }, visibleRowIndices),
    ).toBe('A2');
  });

  it('resolves 4-directional Excel fill-handle bounds along the dominant axis', () => {
    const source = { minRow: 2, maxRow: 3, minCol: 2, maxCol: 3 };

    expect(computeFillPreview(source, 6, 3)).toEqual({
      minRow: 4,
      maxRow: 6,
      minCol: 2,
      maxCol: 3,
      direction: 'down',
    });

    expect(computeFillPreview(source, 0, 2)).toEqual({
      minRow: 0,
      maxRow: 1,
      minCol: 2,
      maxCol: 3,
      direction: 'up',
    });

    expect(computeFillPreview(source, 3, 6)).toEqual({
      minRow: 2,
      maxRow: 3,
      minCol: 4,
      maxCol: 6,
      direction: 'right',
    });

    expect(computeFillPreview(source, 2, 0)).toEqual({
      minRow: 2,
      maxRow: 3,
      minCol: 0,
      maxCol: 1,
      direction: 'left',
    });

    expect(computeFillPreview(source, 2, 2)).toBeNull();
  });

  it('serializes and parses Excel-compatible TSV clipboard payloads including quotes', () => {
    const matrix = [
      ['Alice', '100', 'Line 1\nLine 2'],
      ['Bob "B"', '250.5', 'Tab\tVal'],
    ];
    const range = { minRow: 0, maxRow: 1, minCol: 0, maxCol: 2 };
    const tsv = serializeRangeToTsv(range, [0, 1], matrix);
    const parsed = parseClipboardTsv(tsv);
    expect(parsed).toEqual(matrix);
  });

  it('computes live Excel status-bar statistics across numeric and text cells', () => {
    const matrix = [
      ['10', '20', 'Note'],
      ['1,000', '', '30.5'],
    ];
    const stats = computeSelectionStats(
      { minRow: 0, maxRow: 1, minCol: 0, maxCol: 2 },
      [0, 1],
      matrix,
    );
    expect(stats).toEqual({
      selectedCount: 6,
      nonEmptyCount: 5,
      numericCount: 4,
      sum: 1060.5,
      average: 265.125,
      min: 10,
      max: 1000,
    });
  });

  it('computes bounded virtual windows for both standard and 2,000,000-row datasets', () => {
    // 10,000 rows (1:1 scroll scale)
    const win10k = computeVirtualWindow(10_000, 34, 520, 3400, 8);
    expect(win10k.visibleStart).toBe(100);
    expect(win10k.endIndex - win10k.startIndex).toBeLessThanOrEqual(40);
    expect(win10k.topSpacerHeight + (win10k.endIndex - win10k.startIndex) * 34 + win10k.bottomSpacerHeight).toBe(
      10_000 * 34,
    );

    // 2,000,000 rows (scaled safely under MAX_VIRTUAL_SCROLL_HEIGHT = 10M px)
    const midScrollTop = computeScrollTopForRow(1_000_000, 2_000_000, 34, 520);
    const win2m = computeVirtualWindow(2_000_000, 34, 520, midScrollTop, 8);
    expect(win2m.virtualHeight).toBe(MAX_VIRTUAL_SCROLL_HEIGHT);
    expect(win2m.visibleStart).toBeGreaterThan(999_000);
    expect(win2m.visibleStart).toBeLessThan(1_001_000);
    expect(win2m.endIndex - win2m.startIndex).toBeLessThanOrEqual(40);
  });
});
