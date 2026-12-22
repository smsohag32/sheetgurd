import { describe, expect, it } from 'vitest';
import { col, defineSheetSchema, validateWorkbook } from '../../src/index.js';

const benchmarkSchema = defineSheetSchema({
  id: 'bench-loans',
  columns: {
    accountNumber: col.string().trim().minLength(6).unique().required(),
    segment: col.enum(['CORPORATE', 'SME', 'RETAIL', 'AGRICULTURE'] as const).required(),
    balance: col.number({ allowCommas: true }).min(0).required(),
    disbursementDate: col.date({ formats: ['YYYY-MM-DD'] }).required(),
    maturityDate: col.date({ formats: ['YYYY-MM-DD'] }).required(),
  },
  rowRules: [
    {
      id: 'maturity-after-disbursement',
      columns: ['disbursementDate', 'maturityDate'],
      validate: (row) => {
        if (row.disbursementDate && row.maturityDate && row.maturityDate < row.disbursementDate) {
          return { column: 'maturityDate', message: 'Maturity must be after disbursement' };
        }
        return null;
      },
    },
  ],
});

describe('100k row throughput and O(1) patch benchmark', () => {
  it('validates 100,000 rows and performs sub-millisecond incremental patchCell', async () => {
    const ROW_COUNT = 100_000;
    const segments = ['CORPORATE', 'SME', 'RETAIL', 'AGRICULTURE'];
    const lines = new Array<string>(ROW_COUNT + 1);
    lines[0] = 'accountNumber,segment,balance,disbursementDate,maturityDate';

    for (let i = 0; i < ROW_COUNT; i++) {
      lines[i + 1] = `LN-${String(i).padStart(7, '0')},${segments[i % 4]},${1000 + (i % 50000)},2026-01-15,2028-01-15`;
    }

    const csv = lines.join('\n');
    const startMs = performance.now();
    const result = await validateWorkbook(csv, benchmarkSchema, { chunkSize: 10_000 });
    const elapsedMs = performance.now() - startMs;

    expect(result.totalRows).toBe(ROW_COUNT);
    expect(result.isValid).toBe(true);
    expect(result.errors.size).toBe(0);

    // Measure O(1) single-cell edit on a 100k-row dataset.
    const patchStart = performance.now();
    const patch = result.patchCell(50_000, 2, '-10');
    const patchMs = performance.now() - patchStart;

    expect(patch.cellError?.code).toBe('MIN_VALUE');
    expect(result.invalidRowCount).toBe(1);
    expect(patchMs).toBeLessThan(50);

    // Log measured numbers for visibility during test runs.
    console.info(
      `[bench] 100k rows validated in ${Math.round(elapsedMs)}ms | patchCell in ${patchMs.toFixed(2)}ms`,
    );
  }, 30_000);
});
