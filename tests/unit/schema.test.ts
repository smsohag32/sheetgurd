import { describe, expect, expectTypeOf, it } from 'vitest';
import { col } from '../../src/core/schema/column.js';
import {
  defineSheetSchema,
  type InferSheetRow,
} from '../../src/core/schema/defineSheetSchema.js';

describe('schema DSL and column builders', () => {
  it('infers exact compile-time row types from column definitions', () => {
    const schema = defineSheetSchema({
      id: 'loans',
      columns: {
        accountNumber: col.string().trim().minLength(6).required(),
        balance: col.number({ stripCurrency: true, allowCommas: true }).min(0).required(),
        tenorMonths: col.integer().min(1),
        segment: col.enum(['CORPORATE', 'SME', 'RETAIL'] as const).caseInsensitive().required(),
        reportingDate: col.date({ formats: ['YYYY-MM-DD', 'EXCEL_SERIAL'] }).required(),
        isActive: col.boolean(),
      },
    });

    type LoanRow = InferSheetRow<typeof schema>;

    expectTypeOf<LoanRow>().toEqualTypeOf<{
      accountNumber: string;
      balance: number;
      tenorMonths: number | undefined;
      segment: 'CORPORATE' | 'SME' | 'RETAIL';
      reportingDate: Date;
      isActive: boolean | undefined;
    }>();

    expect(schema.columnKeys).toEqual([
      'accountNumber',
      'balance',
      'tenorMonths',
      'segment',
      'reportingDate',
      'isActive',
    ]);
  });

  it('keeps builders immutable when chaining off a shared base column', () => {
    const baseMoney = col.number({ stripCurrency: true, allowCommas: true }).min(0);
    const requiredMoney = baseMoney.label('Principal').required();
    const optionalMoney = baseMoney.label('Fee').max(1000);

    expect(baseMoney.config.required).toBe(false);
    expect(requiredMoney.config.required).toBe(true);
    expect(optionalMoney.config.required).toBe(false);
    expect(requiredMoney.config.label).toBe('Principal');
    expect(optionalMoney.config.label).toBe('Fee');
  });

  it('validates enum case-insensitively and returns canonical literal casing', () => {
    const segCol = col.enum(['CORPORATE', 'SME', 'RETAIL'] as const).caseInsensitive().required();
    const result = segCol.validateCell('  sme ', 'segment');

    expect(result).toEqual({
      ok: true,
      value: 'SME',
      uniqueKey: undefined,
    });

    const bad = segCol.validateCell('UNKNOWN', 'segment');
    expect(bad.ok).toBe(false);
    if (!bad.ok) {
      expect(bad.code).toBe('ENUM_MISMATCH');
    }
  });

  it('supports custom parsers and post-coercion refiners', () => {
    const accountCol = col
      .string()
      .trim()
      .required()
      .refine((v) => (v.startsWith('LN-') ? null : 'Account must start with LN-'));

    expect(accountCol.validateCell('LN-001', 'account').ok).toBe(true);
    const bad = accountCol.validateCell('AC-001', 'account');
    expect(bad).toEqual({
      ok: false,
      code: 'CUSTOM_ERROR',
      message: 'Account must start with LN-',
    });

    const jsonCol = col.custom<{ id: number }>((raw) => {
      try {
        return { ok: true, value: JSON.parse(raw) as { id: number } };
      } catch {
        return { ok: false, message: 'Invalid JSON payload' };
      }
    });

    expect(jsonCol.validateCell('{"id":42}', 'meta')).toEqual({
      ok: true,
      value: { id: 42 },
      uniqueKey: undefined,
    });
  });

  it('precomputes rowRulesByColumn lookup map', () => {
    const schema = defineSheetSchema({
      id: 'dates',
      columns: {
        start: col.date().required(),
        end: col.date().required(),
      },
      rowRules: [
        {
          id: 'end-after-start',
          columns: ['start', 'end'],
          validate: (row) => {
            if (row.start && row.end && row.end < row.start) {
              return { column: 'end', message: 'End date must be on or after start date' };
            }
            return null;
          },
        },
      ],
    });

    expect(schema.rowRulesByColumn.get('start')).toHaveLength(1);
    expect(schema.rowRulesByColumn.get('end')).toHaveLength(1);
  });
});
