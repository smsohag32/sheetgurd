# sheetguard

Schema-driven Excel and CSV validation, template generation, and error export engine for TypeScript, Node.js, and React/Next.js.

## Subpath Exports

| Entrypoint | Purpose | Runtime |
| --- | --- | --- |
| `sheetguard` | Schema DSL, header resolver, chunked validator, CSV & SheetJS adapters | Node.js / Browser / SSR / Workers |
| `sheetguard/template` | Styled `.xlsx` template generator with native Excel dropdowns & Instructions sheet | Node.js / Browser / Server Actions |
| `sheetguard/exporter` | Visual error-highlighted `.xlsx` reports & clean canonical `.xlsx`/`.csv` exports | Node.js / Browser / Server Actions |
| `sheetguard/react` | `'use client'` hooks (`useSheetValidator`, `useSheetStaging`) with Undo/Redo | React 18/19, Next.js App Router |
| `sheetguard/ui` | Drop-in customizable `<SheetGuardWorkbench />`, `<SheetGrid />`, `<ColumnMapper />`, `<SheetDropzone />` | React 18/19, Next.js App Router |
| `sheetguard/ui/styles.css` | Opt-in CSS variables theme (`--sg-*`) with light & dark mode | Optional stylesheet |

## Installation

```bash
pnpm add sheetguard
# Optional peer dependencies depending on which features you use:
pnpm add xlsx      # Reading .xlsx/.xls files
pnpm add exceljs   # Styled .xlsx templates & error-highlighted .xlsx exports
```

## Quick Start

### 1. Define a Schema Once

```ts
import { col, defineSheetSchema, type InferSheetRow } from 'sheetguard';

export const loansSchema = defineSheetSchema({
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
      .example('LN-2026-000142')
      .required(),
    segment: col
      .enum(['CORPORATE', 'SME', 'RETAIL'] as const)
      .label('Segment')
      .caseInsensitive()
      .example('SME')
      .required(),
    balance: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Outstanding Balance')
      .min(0)
      .example(250000.5)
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

export type LoanRow = InferSheetRow<typeof loansSchema>;
```

### 2. Generate Template, Validate, and Export Reports

```ts
import { validateWorkbook } from 'sheetguard';
import { generateTemplate } from 'sheetguard/template';
import { exportCleanWorkbook, exportErrorReport } from 'sheetguard/exporter';

// Styled .xlsx template with native Excel dropdowns and Instructions sheet
const templateBytes = await generateTemplate(loansSchema, { includeSampleRows: 2 });

// Chunked validation with progress and AbortSignal support
const result = await validateWorkbook(file, loansSchema, {
  chunkSize: 10_000,
  onProgress: ({ percent, processedRows, errorCells }) => {
    console.log(`${percent}% (${processedRows} rows, ${errorCells} error cells)`);
  },
});

// Red-highlighted cells + native Excel cell comments + __VALIDATION_ERRORS__ summary
if (!result.isValid) {
  const errorReportBytes = await exportErrorReport(result, { mode: 'invalid-only' });
}

// Clean canonical output (.xlsx or UTF-8 BOM .csv) or typed JSON rows
const validRows = result.toTypedRows({ onlyValid: true });
const cleanXlsxBytes = await exportCleanWorkbook(result, { format: 'xlsx', onlyValid: true });
```

### 3. React / Next.js Client Component

```tsx
'use client';

import { useSheetValidator } from 'sheetguard/react';
import { loansSchema } from './loansSchema';

export function LoanImportWorkbench() {
  const {
    status,
    progress,
    result,
    validateFile,
    patchCell,
    patchColumnMapping,
    undo,
    redo,
    downloadTemplate,
    downloadErrorReport,
    downloadCleanWorkbook,
  } = useSheetValidator(loansSchema);

  // Connect to any table UI (shadcn/ui, TanStack Virtual, MUI, etc.)
}
```

### 4. Drop-in Customizable UI (`sheetguard/ui`)

```tsx
'use client';

import { SheetGuardWorkbench } from 'sheetguard/ui';
import 'sheetguard/ui/styles.css';
import { loansSchema } from './loansSchema';

export function LoanUploadPage() {
  return (
    <SheetGuardWorkbench
      schema={loansSchema}
      subtitle="Upload monthly core loan snapshot (.xlsx or .csv)"
      // Customize any slot with Tailwind, CSS Modules, or pass `unstyled`
      classNames={{
        primaryButton: 'bg-indigo-600 hover:bg-indigo-700',
      }}
      onComplete={(validRows) => {
        console.log('Ready to submit:', validRows.length);
      }}
    />
  );
}
```

## Performance

Measured via `tests/benchmarks/validate100k.test.ts` (100,000 rows × 5 columns including `.unique()`, date parsing, enum lookup, and cross-column `rowRules`):

- **Full 100k-row validation**: ~1.0s
- **Incremental `patchCell()` on a 100k-row sheet**: < 1ms (O(1) single-cell + uniqueness peer delta)

## Development

```bash
pnpm install
pnpm typecheck
pnpm test
pnpm build
```

## License

MIT
