import ExcelJS from 'exceljs';
import { describe, expect, it } from 'vitest';
import { exportCleanWorkbook, exportErrorReport } from '../../src/exporter/index.js';
import { col, defineSheetSchema, parseCsvText, validateWorkbook } from '../../src/index.js';

const schema = defineSheetSchema({
  id: 'loans',
  sheetName: 'Core_Loans',
  columns: {
    accountNumber: col.string().label('Account Number').trim().unique().required(),
    segment: col.enum(['CORPORATE', 'SME', 'RETAIL'] as const).caseInsensitive().required(),
    balance: col.number({ stripCurrency: true, allowCommas: true }).min(0).required(),
  },
});

describe('exporters', () => {
  it('exports error-highlighted .xlsx with red fill, native cell comments, source row, and summary', async () => {
    const csv = [
      'accountNumber,segment,balance',
      'LN-001,sme,"$10,500.25"',
      'LN-002,UNKNOWN,-50',
    ].join('\n');

    const result = await validateWorkbook(csv, schema);
    expect(result.invalidRowIndices).toEqual([1]);

    const bytes = await exportErrorReport(result, { mode: 'invalid-only' });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(bytes) as unknown as ArrayBuffer);

    const sheet = wb.getWorksheet('Core_Loans_Errors');
    expect(sheet).toBeDefined();
    // Header + 1 invalid row
    expect(sheet!.rowCount).toBe(2);
    // __SOURCE_ROW__ points to Excel row 3 (rowIndex 1 + 2)
    expect(sheet!.getCell('A2').value).toBe(3);

    // Column C (segment) and Column D (balance) are red-highlighted with comments
    const badSegmentCell = sheet!.getCell('C2');
    expect(badSegmentCell.note).toContain('[ENUM_MISMATCH]');
    expect((badSegmentCell.fill as ExcelJS.FillPattern).fgColor?.argb).toBe('FFFEE2E2');

    const badBalanceCell = sheet!.getCell('D2');
    expect(badBalanceCell.note).toContain('[MIN_VALUE]');

    // Summary column E aggregates both errors
    const summary = String(sheet!.getCell('E2').value);
    expect(summary).toContain('segment:');
    expect(summary).toContain('balance:');
  });

  it('exports clean canonical .xlsx and UTF-8 BOM .csv excluding invalid rows', async () => {
    const csv = [
      'accountNumber,segment,balance',
      '  LN-001  ,sme,"$10,500.25"',
      'LN-002,BAD,-10',
    ].join('\n');

    const result = await validateWorkbook(csv, schema);

    // Clean CSV export: verify raw UTF-8 BOM bytes (EF BB BF) before decoding
    const csvBytes = await exportCleanWorkbook(result, { format: 'csv', onlyValid: true });
    expect([csvBytes[0], csvBytes[1], csvBytes[2]]).toEqual([0xef, 0xbb, 0xbf]);
    const csvText = new TextDecoder('utf-8').decode(csvBytes);
    const reparsed = parseCsvText(csvText);
    expect(reparsed.headers).toEqual(['accountNumber', 'segment', 'balance']);
    expect(reparsed.rows).toEqual([['LN-001', 'SME', '10500.25']]);

    // Clean XLSX export
    const xlsxBytes = await exportCleanWorkbook(result, {
      format: 'xlsx',
      onlyValid: true,
      headerStyle: 'label',
    });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(Buffer.from(xlsxBytes) as unknown as ArrayBuffer);
    const sheet = wb.getWorksheet('Core_Loans');
    expect(sheet!.getCell('A1').value).toBe('Account Number');
    expect(sheet!.getCell('A2').value).toBe('LN-001');
    expect(sheet!.getCell('B2').value).toBe('SME');
    expect(sheet!.getCell('C2').value).toBe(10500.25);
  });
});
