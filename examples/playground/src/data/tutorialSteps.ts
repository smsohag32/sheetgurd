/**
 * Developer tutorial guide content & copy-ready code snippets for the
 * SheetGuard Interactive Playground (Simple & Complex SKU examples).
 */

export interface TutorialSection {
  id: string;
  step: string;
  title: string;
  summary: string;
  description: string;
  callout?: {
    label: string;
    text: string;
  };
  codeTitle: string;
  language: string;
  code: string;
}

export const TUTORIAL_SECTIONS: readonly TutorialSection[] = [
  {
    id: 'install',
    step: '01',
    title: 'Install & Choose Entrypoints',
    summary: 'Zero-dependency core with modular subpath exports.',
    description:
      'SheetGuard splits its core validator, ExcelJS template builder, error exporter, headless React hook, and drop-in UI into dedicated entrypoints so your bundle stays lean.',
    callout: {
      label: 'Peer Dependencies',
      text: 'Install `xlsx` only if you parse .xlsx/.xls files, and `exceljs` only if you generate styled Excel templates or highlighted error reports. CSV parsing & validation require zero extra dependencies.',
    },
    codeTitle: 'Terminal',
    language: 'bash',
    code: `# Install core package
npm install sheetguard

# Optional peers (only install what you use)
npm install xlsx     # .xlsx / .xls parsing
npm install exceljs  # Styled .xlsx template & error report exports`,
  },
  {
    id: 'simple-schema',
    step: '02',
    title: 'Define a Simple SKU Schema',
    summary: 'Single source of truth for validation, templates, and TypeScript types.',
    description:
      'Start with a clean 5-column product SKU schema using fluent `col.*` builders. Full TypeScript row types (`InferSheetRow`) are inferred automatically.',
    codeTitle: 'schemas/skuSchema.ts',
    language: 'ts',
    code: `import { col, defineSheetSchema, type InferSheetRow } from 'sheetguard';

export const skuSchema = defineSheetSchema({
  id: 'simple-sku',
  sheetName: 'Products',
  title: 'Product SKU Catalog',
  columns: {
    sku: col.string().label('SKU Code').trim().minLength(4).unique().required(),
    productName: col.string().label('Product Name').trim().minLength(2).required(),
    category: col
      .enum(['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES'] as const)
      .label('Category')
      .caseInsensitive()
      .required(),
    price: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Price (USD)')
      .min(0)
      .required(),
    stock: col.integer().label('Stock Qty').min(0).required(),
  },
});

export type SkuRow = InferSheetRow<typeof skuSchema>;`,
  },
  {
    id: 'complex-rules',
    step: '03',
    title: 'Add Complex Cross-Column Rules',
    summary: 'Validate margins, discounts, dates, and stock/status consistency.',
    description:
      'For real-world enterprise sheets, attach `rowRules` that compare multiple columns on the same row. Whenever a user edits any referenced cell in the grid, SheetGuard re-evaluates the rule in O(1) time.',
    codeTitle: 'schemas/complexSkuSchema.ts',
    language: 'ts',
    code: `import { col, defineSheetSchema } from 'sheetguard';

export const complexSkuSchema = defineSheetSchema({
  id: 'complex-sku',
  sheetName: 'SKU_Master',
  title: 'Complex SKU Pricing & Inventory Matrix',
  columns: {
    sku: col.string().pattern(/^SKU-[A-Z]{2,4}-\\d{4}$/, 'Format: SKU-CAT-0000').unique().required(),
    costPrice: col.number({ stripCurrency: true }).min(0.01).required(),
    salePrice: col.number({ stripCurrency: true }).min(0.01).required(),
    discountPct: col.number().min(0).max(80).required(),
    stockQty: col.integer().min(0).required(),
    status: col.enum(['ACTIVE', 'DRAFT', 'OUT_OF_STOCK'] as const).required(),
  },
  rowRules: [
    {
      id: 'positive-net-margin',
      columns: ['costPrice', 'salePrice', 'discountPct'],
      validate: (row) => {
        const netPrice = row.salePrice * (1 - row.discountPct / 100);
        return netPrice < row.costPrice
          ? { column: 'salePrice', message: 'Net discounted price cannot be below cost price' }
          : null;
      },
    },
    {
      id: 'out-of-stock-consistency',
      columns: ['stockQty', 'status'],
      validate: (row) =>
        row.status === 'OUT_OF_STOCK' && row.stockQty > 0
          ? { column: 'status', message: 'OUT_OF_STOCK requires Stock Qty = 0' }
          : null,
    },
  ],
});`,
  },
  {
    id: 'workbench',
    step: '04',
    title: 'Drop-In Excel Workbench UI',
    summary: 'Full upload, header mapping, Excel editor, and export in ~15 lines.',
    description:
      'Mount `<SheetGuardWorkbench />` in any React or Next.js Client Component. Import `sheetguard/ui/styles.css` to inherit your app theme tokens automatically, or pass `classNames` / `unstyled` for full Tailwind control.',
    callout: {
      label: 'Excel-Grade Grid Built In',
      text: 'Users get cursor-drag cell/row/column selection, 4-way fill handle, Name Box & Formula Bar, TSV copy/paste with Microsoft Excel, column resizing, Undo/Redo, and Edit History out of the box.',
    },
    codeTitle: 'app/products/import/page.tsx',
    language: 'tsx',
    code: `'use client';

import { SheetGuardWorkbench } from 'sheetguard/ui';
import 'sheetguard/ui/styles.css';
import { skuSchema } from '@/schemas/skuSchema';

export default function ProductImportPage() {
  return (
    <SheetGuardWorkbench
      schema={skuSchema}
      subtitle="Upload product SKU sheet (.xlsx or .csv)"
      onComplete={async (validRows) => {
        // Strongly typed as SkuRow[]
        await fetch('/api/products/bulk-import', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({ rows: validRows }),
        });
      }}
    />
  );
}`,
  },
  {
    id: 'headless-server',
    step: '05',
    title: 'Headless Hook, Templates & Error Reports',
    summary: 'Use `useSheetValidator` for custom UIs or run the exact same schema on Node.js.',
    description:
      'Generate styled `.xlsx` templates with native Excel dropdown lists, export red-highlighted error reports with cell comments, or plug `useSheetValidator` into your own shadcn/ui or TanStack table.',
    codeTitle: 'server/skuImport.ts',
    language: 'ts',
    code: `import { validateWorkbook } from 'sheetguard';
import { generateTemplate } from 'sheetguard/template';
import { exportCleanWorkbook, exportErrorReport } from 'sheetguard/exporter';
import { skuSchema } from './skuSchema';

// 1. Generate styled .xlsx template with dropdowns + Instructions sheet
export async function buildSkuTemplate() {
  return generateTemplate(skuSchema, {
    includeSampleRows: 2,
    freezeHeader: true,
    addInstructionsSheet: true,
  });
}

// 2. Validate uploaded buffer & export red-highlighted error report if invalid
export async function handleSkuUpload(buffer: Uint8Array) {
  const result = await validateWorkbook(buffer, skuSchema);

  if (!result.isValid) {
    const errorXlsx = await exportErrorReport(result, {
      mode: 'invalid-only',
      highlightErrorCells: true,
      attachCellComments: true,
    });
    return { ok: false, errorXlsx };
  }

  return {
    ok: true,
    rows: result.toTypedRows({ onlyValid: true }),
    cleanCsv: await exportCleanWorkbook(result, { format: 'csv', onlyValid: true }),
  };
}`,
  },
];

export interface ShortcutItem {
  keys: string[];
  action: string;
  detail: string;
}

export const EXCEL_SHORTCUTS: readonly ShortcutItem[] = [
  {
    keys: ['Drag Cells'],
    action: 'Rectangular Cell Range Selection',
    detail: 'Click and drag across any cells to select a range with Excel green perimeter border & auto-scroll.',
  },
  {
    keys: ['Click / Drag Row #'],
    action: 'Select Full Rows',
    detail: 'Click or drag across row numbers (Shift+Click supported) to select full rows for copying, clearing, or bulk delete.',
  },
  {
    keys: ['Click / Drag Col A–Z'],
    action: 'Select Full Columns',
    detail: 'Click or drag across column headers to select entire columns on the page.',
  },
  {
    keys: ['Corner ◢', 'Ctrl + A'],
    action: 'Select All Visible Cells',
    detail: 'Click the top-left corner triangle or press Ctrl/Cmd + A to select the entire page.',
  },
  {
    keys: ['Drag ■ Handle'],
    action: '4-Way Excel Auto-Fill',
    detail: 'Grab the bottom-right green square to fill down, up, left, or right. Double-click to auto-fill down to the page bottom.',
  },
  {
    keys: ['Ctrl + C', 'Ctrl + X', 'Ctrl + V'],
    action: 'Excel TSV Copy, Cut & Paste',
    detail: 'Copy ranges directly to/from Microsoft Excel or Google Sheets. Pasting 1 value into a multi-cell range fills every cell.',
  },
  {
    keys: ['↑ ↓ ← →', 'Shift + Arrows'],
    action: 'Cell Navigation & Range Extension',
    detail: 'Move active cell, hold Shift to grow/shrink range, or hold Ctrl/Cmd to jump to grid edges.',
  },
  {
    keys: ['Type Directly', 'F2', 'Double-Click'],
    action: 'Instant Inline Editing',
    detail: 'Start typing immediately on any selected cell, press F2 to edit existing text, or Enter/Tab to commit and advance.',
  },
  {
    keys: ['Delete', 'Backspace'],
    action: 'Clear Selected Range',
    detail: 'Wipes every cell in the active selection with O(1) incremental re-validation.',
  },
  {
    keys: ['Ctrl + Z', 'Ctrl + Y'],
    action: 'Undo & Redo + Edit History',
    detail: 'Step backwards/forwards through every inline edit or open the slide-over Edit History drawer.',
  },
  {
    keys: ['Drag Col Edge'],
    action: 'Resize Columns',
    detail: 'Drag the right border of any column header to resize; double-click the border to reset width.',
  },
  {
    keys: ['Select 2+ Cells'],
    action: 'Live Status Bar Aggregations',
    detail: 'Instantly displays Range (R × C), Count, Sum, Average, Min, and Max below the grid.',
  },
];
