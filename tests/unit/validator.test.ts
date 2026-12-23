import { describe, expect, it } from 'vitest';
import { col, defineSheetSchema, validateWorkbook } from '../../src/index.js';

const loansSchema = defineSheetSchema({
  id: 'core-loans',
  sheetName: 'Core_Loans',
  columns: {
    accountNumber: col
      .string()
      .label('Account Number')
      .aliases(['acct_no'])
      .trim()
      .minLength(6)
      .unique()
      .required(),
    segment: col
      .enum(['CORPORATE', 'SME', 'RETAIL'] as const)
      .label('Segment')
      .caseInsensitive()
      .required(),
    balance: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Outstanding Balance')
      .min(0)
      .required(),
    disbursementDate: col.date({ formats: ['YYYY-MM-DD', 'EXCEL_SERIAL'] }).required(),
    maturityDate: col.date({ formats: ['YYYY-MM-DD', 'EXCEL_SERIAL'] }).required(),
  },
  rowRules: [
    {
      id: 'maturity-after-disbursement',
      columns: ['disbursementDate', 'maturityDate'],
      validate: (row) => {
        if (row.disbursementDate && row.maturityDate && row.maturityDate < row.disbursementDate) {
          return {
            column: 'maturityDate',
            message: 'Maturity date must be on or after disbursement date',
          };
        }
        return null;
      },
    },
  ],
  datasetRules: [
    {
      id: 'non-empty',
      validate: (ctx) => (ctx.rowCount === 0 ? 'Uploaded file contains no data rows' : null),
    },
  ],
});

describe('validateWorkbook engine', () => {
  it('validates CSV rows, detects duplicates, cross-column rules, and materializes typed rows', async () => {
    const csv = [
      'acct_no,Segment,Outstanding Balance,disbursementDate,maturityDate',
      'LN-2026-001,sme,"$125,000.50",2026-01-15,2028-01-15',
      'LN-2026-001,RETAIL,50000,2026-05-01,2025-05-01',
      'LN-2026-003,CORPORATE,90000,45658,2027-01-01',
    ].join('\n');

    const progressUpdates: number[] = [];
    const result = await validateWorkbook(csv, loansSchema, {
      chunkSize: 2,
      onProgress: (p) => progressUpdates.push(p.percent),
    });

    expect(result.totalRows).toBe(3);
    expect(result.isValid).toBe(false);
    // Rows 0 and 1 both share duplicate account LN-2026-001; row 1 also violates maturityDate.
    expect(result.invalidRowIndices).toEqual([0, 1]);
    expect(result.validRowCount).toBe(1);
    expect(result.errors.get(0)?.[0]?.code).toBe('DUPLICATE_VALUE');
    expect(result.errors.get(1)?.[0]?.code).toBe('DUPLICATE_VALUE');
    expect(result.errors.get(1)?.[4]?.code).toBe('ROW_RULE_FAILED');
    // Valid row 2 should not exist in the sparse error map.
    expect(result.errors.has(2)).toBe(false);
    expect(progressUpdates[progressUpdates.length - 1]).toBe(100);

    const cleanRows = result.toTypedRows({ onlyValid: true });
    expect(cleanRows).toHaveLength(1);
    expect(cleanRows[0]?.accountNumber).toBe('LN-2026-003');
    expect(cleanRows[0]?.balance).toBe(90000);
    expect(cleanRows[0]?.disbursementDate.toISOString().slice(0, 10)).toBe('2025-01-01');
  });

  it('supports O(1) incremental patchCell() that clears duplicate peers and re-checks rowRules', async () => {
    const csv = [
      'accountNumber,segment,balance,disbursementDate,maturityDate',
      'LN-2026-001,SME,1000,2026-01-01,2027-01-01',
      'LN-2026-001,RETAIL,2000,2026-06-01,2025-06-01',
    ].join('\n');

    const result = await validateWorkbook(csv, loansSchema);
    expect(result.isValid).toBe(false);
    expect(result.invalidRowIndices).toEqual([0, 1]);

    // Fix duplicate account on row 1 -> row 0's DUPLICATE_VALUE should automatically clear!
    const patch1 = result.patchCell(1, 0, 'LN-2026-002');
    expect(patch1.cellError).toBeNull();
    expect(patch1.affectedRows).toEqual(expect.arrayContaining([0, 1]));
    expect(result.errors.has(0)).toBe(false);
    expect(result.invalidRowIndices).toEqual([1]);

    // Fix maturityDate on row 1 -> cross-column row rule clears and sheet becomes 100% valid.
    const patch2 = result.patchCell(1, 4, '2028-06-01');
    expect(patch2.cellError).toBeNull();
    expect(result.isValid).toBe(true);
    expect(result.errorCellCount).toBe(0);
  });

  it('supports manual header remapping via patchColumnMapping()', async () => {
    const csv = [
      'Col_Acct,Segment,Balance_Amt,disbursementDate,maturityDate',
      'LN-2026-010,SME,5000,2026-01-01,2027-01-01',
    ].join('\n');

    const initial = await validateWorkbook(csv, loansSchema);
    expect(initial.headers.missingRequired).toEqual(['accountNumber', 'balance']);
    expect(initial.isValid).toBe(false);

    const remapped = await initial.patchColumnMapping({
      0: 'accountNumber',
      2: 'balance',
    });

    expect(remapped.headers.missingRequired).toEqual([]);
    expect(remapped.isValid).toBe(true);
    expect(remapped.toTypedRows()[0]?.accountNumber).toBe('LN-2026-010');
  });

  it('aborts cleanly when AbortSignal is triggered', async () => {
    const controller = new AbortController();
    controller.abort();

    await expect(
      validateWorkbook('accountNumber,segment,balance,disbursementDate,maturityDate\n', loansSchema, {
        signal: controller.signal,
      }),
    ).rejects.toThrow();
  });

  it('auto-detects the real header row when a report has title banners above the table', async () => {
    const csv = [
      'ECL FIX,,,,',
      'IFRS 9 Risk Suite — Monthly Report,,,,',
      'Head Office Dhaka,,,,',
      'accountNumber,segment,balance,disbursementDate,maturityDate',
      'LN-2026-099,SME,15000,2026-01-01,2027-01-01',
    ].join('\n');

    const result = await validateWorkbook(csv, loansSchema);

    expect(result.headers.headerRowIndex).toBe(3);
    expect(result.headers.missingRequired).toEqual([]);
    expect(result.totalRows).toBe(1);
    expect(result.isValid).toBe(true);
    expect(result.toTypedRows()[0]?.accountNumber).toBe('LN-2026-099');
  });

  it('deletes multiple selected rows and re-validates uniqueness and row indices cleanly', async () => {
    const csv = [
      'accountNumber,segment,balance,disbursementDate,maturityDate',
      'LN-2026-001,SME,1000,2026-01-01,2027-01-01',
      'LN-2026-001,RETAIL,2000,2026-01-01,2027-01-01',
      'LN-2026-003,CORPORATE,3000,2026-01-01,2027-01-01',
    ].join('\n');

    const initial = await validateWorkbook(csv, loansSchema);
    expect(initial.isValid).toBe(false);
    expect(initial.invalidRowIndices).toEqual([0, 1]);

    // Deleting duplicate row 1 should leave rows 0 and 2 completely valid.
    const afterDelete = await initial.deleteRows([1]);
    expect(afterDelete.totalRows).toBe(2);
    expect(afterDelete.isValid).toBe(true);
    expect(afterDelete.toTypedRows().map((r) => r.accountNumber)).toEqual([
      'LN-2026-001',
      'LN-2026-003',
    ]);
  });

  it('runs datasetRules on empty datasets', async () => {
    const result = await validateWorkbook(
      'accountNumber,segment,balance,disbursementDate,maturityDate\n',
      loansSchema,
    );

    expect(result.totalRows).toBe(0);
    expect(result.datasetErrors).toEqual([
      { ruleId: 'non-empty', message: 'Uploaded file contains no data rows' },
    ]);
    expect(result.isValid).toBe(false);
  });
});
