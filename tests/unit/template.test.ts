import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { col, defineSheetSchema } from '../../src/index.js';
import { generateTemplate } from '../../src/template/index.js';

const loansSchema = defineSheetSchema({
  id: 'core-loans',
  sheetName: 'Core_Loans',
  columns: {
    accountNumber: col
      .string()
      .label('Account Number')
      .description('Unique loan account identifier')
      .unique()
      .example('LN-2026-0001')
      .required(),
    segment: col
      .enum(['CORPORATE', 'SME', 'RETAIL'] as const)
      .label('Customer Segment')
      .example('SME')
      .required(),
    notes: col.string().label('Notes').example('Optional remark'),
  },
});

describe('generateTemplate', () => {
  it('generates a styled .xlsx workbook with headers, sample rows, dropdowns, and instructions', async () => {
    const bytes = await generateTemplate(loansSchema, {
      includeSampleRows: 2,
      validationRowCount: 50,
    });

    expect(bytes).toBeInstanceOf(Uint8Array);
    expect(bytes.byteLength).toBeGreaterThan(0);

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);

    const dataSheet = wb.getWorksheet('Core_Loans');
    expect(dataSheet).toBeDefined();

    // Required columns carry `*`, optional columns do not.
    expect(dataSheet!.getCell('A1').value).toBe('Account Number *');
    expect(dataSheet!.getCell('B1').value).toBe('Customer Segment *');
    expect(dataSheet!.getCell('C1').value).toBe('Notes');

    // Sample rows populated from schema examples.
    expect(dataSheet!.getCell('A2').value).toBe('LN-2026-0001');
    expect(dataSheet!.getCell('B3').value).toBe('SME');

    // Native Excel dropdown validation attached to enum column B.
    const validation = dataSheet!.getCell('B2').dataValidation;
    expect(validation?.type).toBe('list');
    expect(validation?.formulae).toEqual(['"CORPORATE,SME,RETAIL"']);

    // Instructions sheet documents all 3 columns.
    const guideSheet = wb.getWorksheet('Instructions');
    expect(guideSheet).toBeDefined();
    expect(guideSheet!.rowCount).toBe(4);
    expect(guideSheet!.getCell('A2').value).toBe('Account Number');
    expect(guideSheet!.getCell('D2').value).toBe('Yes');
  });

  it('offloads long enum lists to a hidden worksheet to avoid Excel 255-char corruption', async () => {
    const manyCodes = Array.from({ length: 40 }, (_, i) => `BRANCH_CODE_${String(i + 1).padStart(3, '0')}`) as [
      string,
      ...string[],
    ];

    const longEnumSchema = defineSheetSchema({
      id: 'branches',
      columns: {
        branch: col.enum(manyCodes).label('Branch').required(),
      },
    });

    const bytes = await generateTemplate(longEnumSchema, {
      addInstructionsSheet: false,
      validationRowCount: 10,
    });

    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);

    const dataSheet = wb.getWorksheet('branches');
    const validation = dataSheet!.getCell('A2').dataValidation;
    expect(validation?.type).toBe('list');
    expect(validation?.formulae?.[0]).toBe("'_SheetGuard_Lists'!$A$1:$A$40");

    const hiddenSheet = wb.getWorksheet('_SheetGuard_Lists');
    expect(hiddenSheet).toBeDefined();
    expect(hiddenSheet!.state).toBe('veryHidden');
  });
});
