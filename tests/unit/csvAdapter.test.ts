import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { csvAdapter, parseCsvText, serializeCsv } from '../../src/adapters/csv.adapter.js';
import { xlsxAdapter } from '../../src/adapters/xlsx.adapter.js';

describe('csv adapter', () => {
  it('parses RFC-4180 quoted fields, escaped quotes, embedded newlines, and UTF-8 BOM', () => {
    const raw =
      '\uFEFFaccountNumber,notes,amount\r\n' +
      'LN-001,"Line 1\nLine ""2"", still quoted",1500.50\r\n' +
      'LN-002,Clean row,2000\r\n' +
      '   , , \r\n';

    const parsed = parseCsvText(raw);

    expect(parsed.headers).toEqual(['accountNumber', 'notes', 'amount']);
    expect(parsed.rows).toEqual([
      ['LN-001', 'Line 1\nLine "2", still quoted', '1500.50'],
      ['LN-002', 'Clean row', '2000'],
    ]);
  });

  it('round-trips serialized CSV with UTF-8 BOM and escaping', async () => {
    const csv = serializeCsv(
      ['name', 'city'],
      [
        ['Sohag, Jr.', 'Dhaka "BD"'],
        ['বাংলা নাম', 'Chattogram'],
      ],
    );

    expect(csv.charCodeAt(0)).toBe(0xfeff);

    const parsed = await csvAdapter.parse(csv);
    expect(parsed.headers).toEqual(['name', 'city']);
    expect(parsed.rows).toEqual([
      ['Sohag, Jr.', 'Dhaka "BD"'],
      ['বাংলা নাম', 'Chattogram'],
    ]);
  });
});

describe('xlsx adapter', () => {
  it('reads an in-memory .xlsx workbook into a compact string[][] matrix', async () => {
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([
      ['Account Number', 'Balance', 'Reporting Date'],
      ['LN-2026-001', 250000.5, 45658],
      ['LN-2026-002', 120000, '2026-12-31'],
      ['', '', ''],
    ]);
    XLSX.utils.book_append_sheet(wb, ws, 'Core_Loans');

    const arrayBuffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
    const parsed = await xlsxAdapter.parse(arrayBuffer, { sheetName: 'Core_Loans' });

    expect(parsed.sheetName).toBe('Core_Loans');
    expect(parsed.headers).toEqual(['Account Number', 'Balance', 'Reporting Date']);
    expect(parsed.rows).toEqual([
      ['LN-2026-001', '250000.5', '45658'],
      ['LN-2026-002', '120000', '2026-12-31'],
    ]);
  });
});
