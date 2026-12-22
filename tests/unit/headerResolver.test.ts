import { describe, expect, it } from 'vitest';
import {
  levenshteinDistance,
  normalizeHeaderToken,
  resolveHeaders,
} from '../../src/core/parser/headerResolver.js';
import { col } from '../../src/core/schema/column.js';
import { defineSheetSchema } from '../../src/core/schema/defineSheetSchema.js';

const loansSchema = defineSheetSchema({
  id: 'loans',
  columns: {
    accountNumber: col
      .string()
      .label('Account Number')
      .aliases(['account_no', 'acctNo', 'loanAccountId'])
      .required(),
    segment: col.enum(['CORPORATE', 'SME', 'RETAIL'] as const).label('Customer Segment').required(),
    notes: col.string().label('Remarks'),
  },
});

describe('header resolver', () => {
  it('normalizes BOM, case, punctuation, and required asterisks', () => {
    expect(normalizeHeaderToken('\uFEFFAccount_No. *')).toBe('accountno');
    expect(normalizeHeaderToken('Customer-Segment')).toBe('customersegment');
  });

  it('computes accurate Levenshtein edit distances', () => {
    expect(levenshteinDistance('accountnumber', 'acountnumber')).toBe(1);
    expect(levenshteinDistance('segment', 'segment')).toBe(0);
    expect(levenshteinDistance('abc', 'xyz')).toBe(3);
  });

  it('resolves exact keys, labels, and aliases while reporting missing required columns', () => {
    const diagnostics = resolveHeaders(['\uFEFFACCT-NO', 'Remarks', 'Extra Col'], loansSchema);

    expect(diagnostics.columnKeyToIndex.get('accountNumber')).toBe(0);
    expect(diagnostics.columnKeyToIndex.get('notes')).toBe(1);
    expect(diagnostics.resolved).toEqual([
      { rawHeader: '\uFEFFACCT-NO', colIndex: 0, columnKey: 'accountNumber', source: 'alias' },
      { rawHeader: 'Remarks', colIndex: 1, columnKey: 'notes', source: 'exact_label' },
    ]);
    expect(diagnostics.missingRequired).toEqual(['segment']);
    expect(diagnostics.unmapped).toEqual([{ rawHeader: 'Extra Col', colIndex: 2 }]);
  });

  it('suggests closest unmatched schema column for typos via fuzzy matching', () => {
    const diagnostics = resolveHeaders(['AcountNumber', 'Customr Segmnt'], loansSchema);

    expect(diagnostics.unmapped).toHaveLength(2);
    expect(diagnostics.unmapped[0]?.suggestion?.columnKey).toBe('accountNumber');
    expect(diagnostics.unmapped[1]?.suggestion?.columnKey).toBe('segment');
  });

  it('applies manual column mapping overrides with highest precedence', () => {
    const diagnostics = resolveHeaders(['Col_A', 'Col_B'], loansSchema, {
      manualMapping: {
        0: 'accountNumber',
        1: 'segment',
      },
    });

    expect(diagnostics.missingRequired).toEqual([]);
    expect(diagnostics.resolved).toEqual([
      { rawHeader: 'Col_A', colIndex: 0, columnKey: 'accountNumber', source: 'manual' },
      { rawHeader: 'Col_B', colIndex: 1, columnKey: 'segment', source: 'manual' },
    ]);
  });
});
