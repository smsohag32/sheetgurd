# sheetguard

Schema-driven Excel and CSV validation, template generation, and error export engine for TypeScript, Node.js, and React/Next.js.

## Features

- **Single Schema, Full Type Inference**: Define columns once with `defineSheetSchema` and `col.*` builders and infer row types via `InferSheetRow<typeof schema>`.
- **Header Resolution & Fuzzy Matching**: Case- and punctuation-insensitive header matching with aliases, manual remapping (`patchColumnMapping`), and Levenshtein typo suggestions.
- **Built for Large Sheets**: Compact `string[][]` matrix storage, sparse `Map<rowIdx, Record<colIdx, CellError>>` error maps (zero allocation for valid rows), chunked async validation, and `AbortSignal` cancellation.
- **O(1) Incremental Cell Patching**: `patchCell(rowIdx, colIdx, value)` re-validates only the edited cell, dependent `rowRules`, and `.unique()` peer rows.
- **Zero-Dep CSV & Optional SheetJS**: Built-in RFC-4180 CSV parser/serializer with UTF-8 BOM support, plus a lazy-loaded `xlsx` adapter for `.xlsx`/`.xls` files.

## Quick Start

```ts
import { col, defineSheetSchema, validateWorkbook, type InferSheetRow } from 'sheetguard';

const loansSchema = defineSheetSchema({
  id: 'core-loans',
  sheetName: 'Core_Loans',
  columns: {
    accountNumber: col
      .string()
      .label('Account Number')
      .aliases(['acct_no', 'accountId'])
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
});

type LoanRow = InferSheetRow<typeof loansSchema>;

const result = await validateWorkbook(file, loansSchema, {
  chunkSize: 10_000,
  onProgress: ({ percent, processedRows, errorCells }) => {
    console.log(`${percent}% (${processedRows} rows, ${errorCells} error cells)`);
  },
});

if (result.isValid) {
  const rows: LoanRow[] = result.toTypedRows({ onlyValid: true });
}
```

## Development

```bash
pnpm install
pnpm typecheck
pnpm test
pnpm build
```

## License

MIT
