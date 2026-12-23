<div align="center">

# sheetguard

**Schema-driven Excel & CSV validation, styled template generation, error export, and interactive repair UI for TypeScript, Node.js, React, and Next.js.**

[![npm version](https://img.shields.io/npm/v/sheetguard?style=flat-square&color=0f172a)](https://www.npmjs.com/package/sheetguard)
[![license](https://img.shields.io/npm/l/sheetguard?style=flat-square&color=16a34a)](./LICENSE)
[![TypeScript](https://img.shields.io/badge/TypeScript-Strict-3178c6?style=flat-square)](https://www.typescriptlang.org/)
[![Zero Core Deps](https://img.shields.io/badge/Core_Dependencies-0-0f172a?style=flat-square)](#package-entrypoints)

</div>

---

Define your spreadsheet schema once and get five production capabilities automatically:

1. **Smart Parsing & Auto-Header Detection** — Parses `.xlsx`, `.xls`, and `.csv` with case/punctuation-insensitive aliases, automatic banner/title-row skipping, and Levenshtein fuzzy header suggestions.
2. **High-Throughput Validation (100k–1M+ Rows)** — Compact `string[][]` matrix storage, sparse error maps (zero heap allocation for valid rows), chunked async execution, `AbortSignal` cancellation, cross-column `rowRules`, and O(1) dataset `.unique()` checks.
3. **Styled `.xlsx` Template Generator** — Generates ready-to-fill Excel workbooks directly from your schema with frozen headers, required `*` markers, sample rows, native Excel dropdown lists for `enum` fields, and an `Instructions` data-dictionary sheet.
4. **Visual Error & Clean Exporters** — Exports failed rows back to Excel with red-highlighted cells, native Excel cell comments (`[CODE] message`), `__SOURCE_ROW__`, and `__VALIDATION_ERRORS__` summary — or exports clean canonical `.xlsx` / UTF-8 BOM `.csv` / typed JSON.
5. **Headless React Hooks & Drop-in UI** — Next.js App Router (`'use client'`) hooks and theme-adaptive UI components featuring inline editing, enum dropdowns, multi-row delete, cell-range clear, Excel fill-handle drag-down, Find & Replace, and slide-over Edit History.

---

## Package Entrypoints

`sheetguard` uses subpath exports so you only bundle what you import:

| Import Path | What It Provides | Runtime |
| --- | --- | --- |
| `sheetguard` | `defineSheetSchema`, `col.*`, `validateWorkbook`, CSV & SheetJS adapters, i18n | Node.js, Browser, SSR, Workers |
| `sheetguard/template` | `generateTemplate` (styled `.xlsx` with native Excel dropdowns & `Instructions`) | Node.js, Browser, Server Actions |
| `sheetguard/exporter` | `exportErrorReport` (red cells + comments) & `exportCleanWorkbook` (`.xlsx`/`.csv`) | Node.js, Browser, Server Actions |
| `sheetguard/react` | `useSheetValidator` (Undo/Redo, `editHistory`, `deleteRows`) & `useSheetStaging` | React 18/19, Next.js App Router |
| `sheetguard/ui` | `<SheetGuardWorkbench />`, `<SheetGrid />`, `<ColumnMapper />`, `<EditHistoryDrawer />`, `<SheetSelect />` | React 18/19, Next.js App Router |
| `sheetguard/ui/styles.css` | Opt-in CSS variables theme that auto-inherits host CSS tokens (`--card`, `--primary`, etc.) | Optional stylesheet |

---

## Installation

```bash
npm install sheetguard
# or
pnpm add sheetguard
```

Install only the optional peer dependencies your app needs:

```bash
pnpm add xlsx      # Required only for reading .xlsx / .xls workbooks
pnpm add exceljs   # Required only for sheetguard/template & styled .xlsx exports
```

> CSV parsing/exporting and the core validation engine have **zero runtime dependencies**.

---

## Quick Start

### 1. Define Your Schema Once

```ts
import { col, defineSheetSchema, type InferSheetRow } from 'sheetguard';

export const loansSchema = defineSheetSchema({
  id: 'core-loans',
  sheetName: 'Core_Loans',
  title: 'Core Loans Master Snapshot',
  columns: {
    accountNumber: col
      .string()
      .label('Account Number')
      .aliases(['acct_no', 'accountId', 'loanAccountNo'])
      .trim()
      .minLength(6)
      .unique()
      .example('LN-2026-000142')
      .required(),

    segment: col
      .enum(['CORPORATE', 'SME', 'RETAIL', 'AGRICULTURE'] as const)
      .label('Customer Segment')
      .aliases(['customerSegment', 'seg'])
      .caseInsensitive()
      .example('SME')
      .required(),

    balance: col
      .number({ stripCurrency: true, allowCommas: true, allowAccountingNegatives: true })
      .label('Outstanding Balance')
      .min(0)
      .example(250000.5)
      .required(),

    disbursementDate: col
      .date({ formats: ['YYYY-MM-DD', 'DD/MM/YYYY', 'EXCEL_SERIAL'] })
      .label('Disbursement Date')
      .example('2026-01-15')
      .required(),

    maturityDate: col
      .date({ formats: ['YYYY-MM-DD', 'DD/MM/YYYY', 'EXCEL_SERIAL'] })
      .label('Maturity Date')
      .example('2028-01-15')
      .required(),
  },

  // Cross-column rules (automatically re-evaluated on incremental patchCell)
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

  // Dataset-level rules
  datasetRules: [
    {
      id: 'non-empty',
      validate: (ctx) => (ctx.rowCount === 0 ? 'Uploaded file contains no data rows' : null),
    },
  ],
});

// Full compile-time TypeScript inference:
export type LoanRow = InferSheetRow<typeof loansSchema>;
```

---

### 2. Drop-In Interactive Workbench (`sheetguard/ui`)

Render a complete upload, header-mapping, validation, inline-repair, and export workflow in ~20 lines:

```tsx
'use client';

import { SheetGuardWorkbench } from 'sheetguard/ui';
import 'sheetguard/ui/styles.css';
import { loansSchema } from './loansSchema';

export function LoanImportPage() {
  return (
    <SheetGuardWorkbench
      schema={loansSchema}
      subtitle="Upload monthly core loan snapshot (.xlsx or .csv)"
      onComplete={(validRows) => {
        // Strongly typed as LoanRow[]
        console.log('Submitting valid rows:', validRows.length);
      }}
    />
  );
}
```

#### Built-in Spreadsheet Editor Features (`<SheetGrid />`)
- **Inline Editing & Enum Dropdowns** — Double-click any cell to edit; `enum` columns automatically open a searchable `<SheetSelect />` dropdown.
- **Multi-Cell Range Selection & Clear** — Click and drag (or `Shift+Click`) across cells and press `Delete` / `Backspace` (or click **Clear**) to wipe all selected values at once.
- **Excel Fill-Handle Drag-Down** — Grab the bottom-right corner handle on any selected cell/range and drag down to fill rows below with live green preview.
- **Multi-Row Selection & Bulk Delete** — Select rows via checkboxes (`Shift+Click` supported) and click **Delete Rows** to remove and re-validate cleanly.
- **Find & Replace + Jump to Next Error** — Bulk-replace exact values across visible rows or step through red error cells one by one.
- **Edit History Drawer + Undo/Redo** — Compact **Edits (`N`)** pill before Undo opens a slide-over drawer with `old → new` diffs, timestamps, **Undo Last**, and per-edit **Revert**.

---

### 3. Headless React Hooks (`sheetguard/react`)

Build a 100% custom UI with shadcn/ui, TanStack Virtual, MUI, or AntD:

```tsx
'use client';

import { useSheetValidator } from 'sheetguard/react';
import { loansSchema } from './loansSchema';

export function CustomLoanImporter() {
  const {
    status,          // 'idle' | 'parsing' | 'validating' | 'ready' | 'error'
    progress,        // { phase, processedRows, totalRows, percent, errorCells }
    result,          // Compact matrix, sparse errors Map, header diagnostics
    revision,        // Monotonic counter bumped on in-place edits
    editHistory,     // readonly CellEditEntry[]
    canUndo,
    canRedo,
    validateFile,
    patchCell,       // O(1) incremental cell re-validation
    deleteRows,      // Bulk row removal + re-validation
    patchColumnMapping,
    undo,
    redo,
    revertEdit,
    downloadTemplate,
    downloadErrorReport,
    downloadCleanWorkbook,
    cancel,
    reset,
  } = useSheetValidator(loansSchema);

  // Wire into your own table or virtualizer...
}
```

---

### 4. Node.js, Server Actions & Vanilla JS

```ts
import { validateWorkbook } from 'sheetguard';
import { generateTemplate } from 'sheetguard/template';
import { exportCleanWorkbook, exportErrorReport } from 'sheetguard/exporter';

// 1. Generate a styled .xlsx template with native Excel dropdowns & Instructions sheet
const templateBytes = await generateTemplate(loansSchema, {
  includeSampleRows: 2,
  freezeHeader: true,
  addInstructionsSheet: true,
});

// 2. Validate any File, Blob, ArrayBuffer, Uint8Array, or CSV string
const result = await validateWorkbook(file, loansSchema, {
  chunkSize: 10_000,
  headerScanRows: 15, // Auto-skips company title banners / blank top rows
  onProgress: ({ percent, processedRows, errorCells }) => {
    console.log(`${percent}% — ${processedRows} rows (${errorCells} error cells)`);
  },
});

// 3. Export red-highlighted .xlsx error report with native Excel cell comments
if (!result.isValid) {
  const errorReportBytes = await exportErrorReport(result, {
    mode: 'invalid-only',
    highlightErrorCells: true,
    attachCellComments: true,
    appendErrorSummaryColumn: true,
  });
}

// 4. Materialize typed rows or export clean .xlsx / UTF-8 BOM .csv
const validRows = result.toTypedRows({ onlyValid: true });
const cleanCsvBytes = await exportCleanWorkbook(result, { format: 'csv', onlyValid: true });
```

---

## Styling & Customization (`sheetguard/ui`)

`sheetguard/ui` never locks you into a CSS framework:

1. **Auto-Adaptive Host Theme (Zero Config)** — Importing `sheetguard/ui/styles.css` automatically inherits standard host CSS variables (`--card`, `--background`, `--foreground`, `--primary`, `--border`, `--muted`, `--destructive`, `--radius`) and `.dark` mode, so it blends into shadcn/ui and Tailwind apps out of the box.
2. **CSS Custom Properties** — Override any `--sg-*` token (`--sg-primary`, `--sg-radius`, `--sg-danger`, `--sg-bg`, etc.) on `:root` or a wrapper container.
3. **Per-Slot `classNames` & `styles`** — Customize individual elements (`root`, `header`, `dropzone`, `mapper`, `toolbar`, `table`, `errorCell`, `primaryButton`, `drawer`, etc.) with Tailwind or CSS Modules.
4. **`unstyled` Mode** — Pass `unstyled` to strip all default `sg-*` classes while keeping semantic `data-slot` and `data-invalid` attributes.

---

## i18n & Deterministic Error Codes

Every cell error carries a deterministic `code` (`REQUIRED`, `MIN_LENGTH`, `MAX_LENGTH`, `PATTERN_MISMATCH`, `INVALID_NUMBER`, `NOT_INTEGER`, `MIN_VALUE`, `MAX_VALUE`, `INVALID_DATE`, `DATE_BEFORE_MIN`, `DATE_AFTER_MAX`, `INVALID_BOOLEAN`, `ENUM_MISMATCH`, `DUPLICATE_VALUE`, `ROW_RULE_FAILED`, `CUSTOM_ERROR`).

Override any message globally or per validation call:

```ts
const result = await validateWorkbook(file, loansSchema, {
  messages: {
    REQUIRED: ({ label }) => `${label} আবশ্যক`,
    INVALID_DATE: ({ label }) => `${label} সঠিক তারিখ হতে হবে`,
  },
});
```

---

## Performance

Measured on `tests/benchmarks/validate100k.test.ts` (**100,000 rows × 5 columns** including `.unique()`, date coercion, enum matching, and cross-column `rowRules`):

- **Full 100k-row validation:** ~1.0–1.5s (non-blocking chunked execution)
- **Single-cell `patchCell()` on a 100k-row sheet:** **< 1 ms** (O(1) cell + uniqueness peer delta)
- **Valid-row error memory overhead:** **0 bytes** (sparse `Map<rowIndex, Record<colIndex, CellError>>`)

---

## Development

```bash
pnpm install
pnpm typecheck
pnpm test
pnpm build
```

## License

MIT © [Sohag Sheik](https://github.com/smsohag32)
