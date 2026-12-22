import { describe, expect, it } from 'vitest';
import {
  excelSerialToUtcDate,
  formatIsoDate,
  parseDateValue,
} from '../../src/core/coercer/date.js';
import {
  parseBooleanValue,
  parseNumberValue,
} from '../../src/core/coercer/primitives.js';

describe('date coercion', () => {
  it('parses YYYY-MM-DD strictly in UTC', () => {
    const date = parseDateValue('2026-12-31', ['YYYY-MM-DD']);
    expect(date).not.toBeNull();
    expect(formatIsoDate(date!)).toBe('2026-12-31');
  });

  it('rejects impossible calendar dates instead of rolling over', () => {
    expect(parseDateValue('2026-02-30', ['YYYY-MM-DD'])).toBeNull();
    expect(parseDateValue('2025-02-29', ['YYYY-MM-DD'])).toBeNull();
    expect(parseDateValue('2024-02-29', ['YYYY-MM-DD'])).not.toBeNull();
  });

  it('respects format precedence for ambiguous slash dates', () => {
    const dmy = parseDateValue('03/04/2026', ['DD/MM/YYYY', 'MM/DD/YYYY']);
    const mdy = parseDateValue('03/04/2026', ['MM/DD/YYYY', 'DD/MM/YYYY']);

    expect(formatIsoDate(dmy!)).toBe('2026-04-03');
    expect(formatIsoDate(mdy!)).toBe('2026-03-04');
  });

  it('handles Excel 1900 serial dates and rejects serial 60 (1900-02-29 bug)', () => {
    // 45658 is 2025-01-01 in Excel's 1900 date system.
    const modern = excelSerialToUtcDate(45658);
    expect(formatIsoDate(modern!)).toBe('2025-01-01');

    // Serial 1 is 1900-01-01; serial 59 is 1900-02-28; serial 61 is 1900-03-01.
    expect(formatIsoDate(excelSerialToUtcDate(1)!)).toBe('1900-01-01');
    expect(formatIsoDate(excelSerialToUtcDate(59)!)).toBe('1900-02-28');
    expect(excelSerialToUtcDate(60)).toBeNull();
    expect(formatIsoDate(excelSerialToUtcDate(61)!)).toBe('1900-03-01');
  });
});

describe('primitive coercion', () => {
  it('parses numbers with currency, commas, and accounting negatives', () => {
    expect(parseNumberValue('250000.5')).toBe(250000.5);
    expect(parseNumberValue('$1,250,000.75', { stripCurrency: true, allowCommas: true })).toBe(
      1250000.75,
    );
    expect(parseNumberValue('BDT 45,000', { stripCurrency: true, allowCommas: true })).toBe(45000);
    expect(
      parseNumberValue('($420.50)', {
        stripCurrency: true,
        allowCommas: true,
        allowAccountingNegatives: true,
      }),
    ).toBe(-420.5);
  });

  it('rejects empty strings, hex literals, Infinity, and malformed commas', () => {
    expect(parseNumberValue('')).toBeNull();
    expect(parseNumberValue('   ')).toBeNull();
    expect(parseNumberValue('Infinity')).toBeNull();
    expect(parseNumberValue('0x10')).toBeNull();
    expect(parseNumberValue('1,,000', { allowCommas: true })).toBeNull();
  });

  it('parses booleans case-insensitively and supports custom tokens', () => {
    expect(parseBooleanValue('YES')).toBe(true);
    expect(parseBooleanValue('0')).toBe(false);
    expect(parseBooleanValue('maybe')).toBeNull();
    expect(
      parseBooleanValue('active', { truthyValues: ['active'], falsyValues: ['inactive'] }),
    ).toBe(true);
  });
});
