/**
 * Pre-built interactive demo scenarios for the SheetGuard Playground.
 *
 * Covers the full spectrum from a clean, minimal Simple Schema (4 columns)
 * to a real-world Complex SKU & Inventory Matrix (multi-column rules, unique SKUs,
 * currency/date coercion, enums, and a 10,000-row high-scale SKU stress test).
 */

import { col, defineSheetSchema, type ColumnRecord, type SheetSchema } from 'sheetguard';

export interface PlaygroundScenario {
  id: string;
  name: string;
  category: string;
  badge: string;
  description: string;
  highlights: string[];
  schema: SheetSchema<ColumnRecord>;
  schemaCode: string;
  createSampleFile: () => File;
}

/* -------------------------------------------------------------------------- */
/* 1. Simple Contacts List (Beginner / Quick Start)                           */
/* -------------------------------------------------------------------------- */

const simpleContactsSchema = defineSheetSchema({
  id: 'simple-contacts',
  sheetName: 'Contacts',
  title: 'Simple Contacts Directory',
  columns: {
    name: col.string().label('Full Name').trim().minLength(2).example('Sohag Sheik').required(),
    email: col
      .string()
      .label('Email Address')
      .trim()
      .pattern(/^[^\s@]+@[^\s@]+\.[^\s@]+$/, 'Enter a valid email address')
      .unique()
      .example('sohag@example.com')
      .required(),
    role: col
      .enum(['ADMIN', 'EDITOR', 'VIEWER'] as const)
      .label('Role')
      .caseInsensitive()
      .example('EDITOR')
      .required(),
    active: col.boolean().label('Active').example(true).required(),
  },
});

function createSimpleContactsFile(): File {
  const csv = [
    'Full Name,Email Address,Role,Active',
    'Amina Rahman,amina@example.com,ADMIN,true',
    'Tariq Hasan,tariq@example.com,EDITOR,true',
    'Nadia Karim,not-an-email,VIEWER,true',
    'Farhan Kabir,farhan@example.com,SUPERUSER,yes',
    'Sadia Islam,amina@example.com,EDITOR,true',
    'Imran Hossain,imran@example.com,VIEWER,false',
    'Raisa Chowdhury,raisa@example.com,ADMIN,true',
    'Tanvir Ahmed,tanvir@example.com,EDITOR,true',
  ].join('\n');
  return new File([csv], 'simple_contacts.csv', { type: 'text/csv;charset=utf-8' });
}

const SIMPLE_CONTACTS_CODE = `import { col, defineSheetSchema } from 'sheetguard';

export const contactsSchema = defineSheetSchema({
  id: 'simple-contacts',
  sheetName: 'Contacts',
  title: 'Simple Contacts Directory',
  columns: {
    name: col.string().label('Full Name').trim().minLength(2).required(),
    email: col.string().label('Email Address')
      .pattern(/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/, 'Enter a valid email')
      .unique()
      .required(),
    role: col.enum(['ADMIN', 'EDITOR', 'VIEWER'] as const).caseInsensitive().required(),
    active: col.boolean().label('Active').required(),
  },
});`;

/* -------------------------------------------------------------------------- */
/* 2. Simple Product SKU List (Everyday Catalog)                              */
/* -------------------------------------------------------------------------- */

const simpleSkuSchema = defineSheetSchema({
  id: 'simple-sku',
  sheetName: 'Products',
  title: 'Simple Product SKU List',
  columns: {
    sku: col.string().label('SKU Code').trim().minLength(4).unique().example('SKU-1001').required(),
    productName: col.string().label('Product Name').trim().minLength(2).example('Wireless Mouse').required(),
    category: col
      .enum(['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES'] as const)
      .label('Category')
      .caseInsensitive()
      .example('ELECTRONICS')
      .required(),
    price: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Price (USD)')
      .min(0)
      .example(49.99)
      .required(),
    stock: col.integer().label('Stock Qty').min(0).example(120).required(),
  },
});

function createSimpleSkuFile(): File {
  const csv = [
    'SKU Code,Product Name,Category,Price (USD),Stock Qty',
    'SKU-1001,Wireless Ergonomic Mouse,ELECTRONICS,"$49.99",140',
    'SKU-1002,Cotton Crewneck Tee,APPAREL,"$24.50",310',
    'SKU-1003,Ceramic Coffee Mug,HOME,"$16.00",85',
    'SKU-1004,USB-C Fast Cable,GADGETS,"$12.99",200',
    'SKU-1005,Desk Organizer Tray,HOME,-15,42',
    'SKU-1006,Laptop Cooling Pad,ELECTRONICS,"$39.00",14.5',
    'SKU-1001,Duplicate Mouse Entry,ELECTRONICS,"$49.99",20',
    'SKU-1008,Leather Card Holder,ACCESSORIES,"$29.00",95',
    'SKU-1009,LED Monitor Light Bar,ELECTRONICS,"$64.00",60',
    'SKU-1010,Stainless Water Bottle,HOME,"$22.00",175',
  ].join('\n');
  return new File([csv], 'simple_sku_list.csv', { type: 'text/csv;charset=utf-8' });
}

const SIMPLE_SKU_CODE = `import { col, defineSheetSchema } from 'sheetguard';

export const simpleSkuSchema = defineSheetSchema({
  id: 'simple-sku',
  sheetName: 'Products',
  title: 'Simple Product SKU List',
  columns: {
    sku: col.string().label('SKU Code').trim().minLength(4).unique().required(),
    productName: col.string().label('Product Name').trim().minLength(2).required(),
    category: col.enum(['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES'] as const)
      .caseInsensitive().required(),
    price: col.number({ stripCurrency: true, allowCommas: true }).label('Price (USD)').min(0).required(),
    stock: col.integer().label('Stock Qty').min(0).required(),
  },
});`;

/* -------------------------------------------------------------------------- */
/* 3. Complex SKU Pricing & Warehouse Matrix (Enterprise)                     */
/* -------------------------------------------------------------------------- */

const complexSkuSchema = defineSheetSchema({
  id: 'complex-sku-matrix',
  sheetName: 'SKU_Master',
  title: 'Complex SKU Pricing, Margin & Warehouse Matrix',
  columns: {
    sku: col
      .string()
      .label('SKU Code')
      .aliases(['sku_id', 'itemCode', 'productSku'])
      .trim()
      .pattern(/^SKU-[A-Z]{2,4}-\d{4}$/, 'Format must be SKU-CAT-0000 (e.g. SKU-EL-1001)')
      .unique()
      .example('SKU-EL-1001')
      .required(),
    productName: col.string().label('Product Name').trim().minLength(3).required(),
    category: col
      .enum(['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES', 'BEAUTY'] as const)
      .label('Category')
      .caseInsensitive()
      .required(),
    warehouse: col
      .enum(['DHAKA-HUB', 'CHITTAGONG', 'SYLHET', 'GLOBAL-3PL'] as const)
      .label('Warehouse')
      .caseInsensitive()
      .required(),
    costPrice: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Cost Price')
      .min(0.01)
      .required(),
    salePrice: col
      .number({ stripCurrency: true, allowCommas: true })
      .label('Sale Price')
      .min(0.01)
      .required(),
    discountPct: col
      .number()
      .label('Discount %')
      .min(0)
      .max(80)
      .required(),
    stockQty: col.integer().label('Stock Qty').min(0).required(),
    reorderLevel: col.integer().label('Reorder Level').min(0).required(),
    launchDate: col
      .date({ formats: ['YYYY-MM-DD', 'DD/MM/YYYY', 'EXCEL_SERIAL'] })
      .label('Launch Date')
      .required(),
    status: col
      .enum(['ACTIVE', 'DRAFT', 'OUT_OF_STOCK', 'DISCONTINUED'] as const)
      .label('Status')
      .caseInsensitive()
      .required(),
  },
  rowRules: [
    {
      id: 'positive-net-margin',
      columns: ['costPrice', 'salePrice', 'discountPct'],
      validate: (row) => {
        if (
          typeof row.costPrice === 'number' &&
          typeof row.salePrice === 'number' &&
          typeof row.discountPct === 'number'
        ) {
          const netPrice = row.salePrice * (1 - row.discountPct / 100);
          if (netPrice < row.costPrice) {
            return {
              column: 'salePrice',
              message: `Net price after ${row.discountPct}% discount (${netPrice.toFixed(2)}) is below cost (${row.costPrice.toFixed(2)})`,
            };
          }
        }
        return null;
      },
    },
    {
      id: 'out-of-stock-consistency',
      columns: ['stockQty', 'status'],
      validate: (row) => {
        if (row.status === 'OUT_OF_STOCK' && typeof row.stockQty === 'number' && row.stockQty > 0) {
          return {
            column: 'status',
            message: 'Status cannot be OUT_OF_STOCK when Stock Qty is greater than 0',
          };
        }
        return null;
      },
    },
  ],
  datasetRules: [
    {
      id: 'non-empty',
      validate: (ctx) => (ctx.rowCount === 0 ? 'Uploaded file contains no SKU rows' : null),
    },
  ],
});

function createComplexSkuFile(): File {
  const csv = [
    'SKU Code,Product Name,Category,Warehouse,Cost Price,Sale Price,Discount %,Stock Qty,Reorder Level,Launch Date,Status',
    'SKU-EL-1001,Mechanical Keyboard Pro,ELECTRONICS,DHAKA-HUB,"$68.00","$129.00",10,145,25,2026-01-10,ACTIVE',
    'SKU-EL-1002,Noise-Canceling Headset,ELECTRONICS,DHAKA-HUB,"$95.00","$110.00",25,64,15,2026-02-01,ACTIVE',
    'SKU-AP-2001,Merino Wool Hoodie,APPAREL,CHITTAGONG,"$32.50","$79.00",15,210,40,15/02/2026,ACTIVE',
    'SKU-BAD-99,Minimalist Desk Lamp,HOME,DHAKA-HUB,"$24.00","$59.00",5,88,20,2026-03-01,ACTIVE',
    'SKU-AC-3001,USB-C 100W GaN Charger,ACCESSORIES,GLOBAL-3PL,"$21.00","$49.00",0,320,50,2026-03-12,OUT_OF_STOCK',
    'SKU-HM-4001,Ceramic Pour-Over Set,HOME,SYLHET,"$18.00","$44.00",10,12.5,10,2026-04-01,ACTIVE',
    'SKU-BT-5001,Vitamin C Daily Serum,BEAUTY,DHAKA-HUB,"$9.50","$28.00",90,190,30,2026-04-15,ACTIVE',
    'SKU-EL-1001,Duplicate Keyboard Entry,ELECTRONICS,DHAKA-HUB,"$68.00","$129.00",0,15,10,2026-05-01,DRAFT',
    'SKU-AP-2002,Linen Summer Shirt,APPAREL,CHITTAGONG,"$19.00","$48.00",10,0,20,bad-date,OUT_OF_STOCK',
    'SKU-AC-3002,Aluminum Laptop Stand,ACCESSORIES,GLOBAL-3PL,"$19.50","$45.00",5,190,30,2026-05-20,ACTIVE',
    'SKU-HM-4002,Smart Air Purifier,HOME,DHAKA-HUB,"$85.00","$179.00",12,42,10,2026-06-01,ACTIVE',
    'SKU-EL-1003,4K Webcam Studio,ELECTRONICS,SYLHET,"$52.00","$119.00",8,76,15,2026-06-10,ACTIVE',
  ].join('\n');
  return new File([csv], 'complex_sku_matrix.csv', { type: 'text/csv;charset=utf-8' });
}

const COMPLEX_SKU_CODE = `import { col, defineSheetSchema } from 'sheetguard';

export const complexSkuSchema = defineSheetSchema({
  id: 'complex-sku-matrix',
  sheetName: 'SKU_Master',
  title: 'Complex SKU Pricing, Margin & Warehouse Matrix',
  columns: {
    sku: col.string().label('SKU Code')
      .pattern(/^SKU-[A-Z]{2,4}-\\d{4}$/, 'Format: SKU-CAT-0000')
      .unique().required(),
    productName: col.string().label('Product Name').trim().minLength(3).required(),
    category: col.enum(['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES', 'BEAUTY'] as const).required(),
    warehouse: col.enum(['DHAKA-HUB', 'CHITTAGONG', 'SYLHET', 'GLOBAL-3PL'] as const).required(),
    costPrice: col.number({ stripCurrency: true, allowCommas: true }).min(0.01).required(),
    salePrice: col.number({ stripCurrency: true, allowCommas: true }).min(0.01).required(),
    discountPct: col.number().label('Discount %').min(0).max(80).required(),
    stockQty: col.integer().min(0).required(),
    reorderLevel: col.integer().min(0).required(),
    launchDate: col.date({ formats: ['YYYY-MM-DD', 'DD/MM/YYYY', 'EXCEL_SERIAL'] }).required(),
    status: col.enum(['ACTIVE', 'DRAFT', 'OUT_OF_STOCK', 'DISCONTINUED'] as const).required(),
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
});`;

/* -------------------------------------------------------------------------- */
/* 4. 10,000-Row High-Scale SKU Stress Benchmark                              */
/* -------------------------------------------------------------------------- */

function createBulkSkuBenchmarkFile(): File {
  const categories = ['ELECTRONICS', 'APPAREL', 'HOME', 'ACCESSORIES'];
  const lines: string[] = ['SKU Code,Product Name,Category,Price (USD),Stock Qty'];

  for (let i = 1; i <= 10_000; i++) {
    const sku = `SKU-${String(i).padStart(5, '0')}`;
    const name = `Catalog Item #${i}`;
    if (i % 250 === 0) {
      lines.push(`${sku},${name},UNKNOWN_CAT,${(15 + (i % 200)).toFixed(2)},${i % 300}`);
    } else if (i % 400 === 0) {
      lines.push(`${sku},${name},${categories[i % 4]},-19.99,${i % 100}`);
    } else {
      lines.push(`${sku},${name},${categories[i % 4]},${(12 + (i % 280)).toFixed(2)},${10 + (i % 500)}`);
    }
  }
  return new File([lines.join('\n')], 'sku_10k_benchmark.csv', { type: 'text/csv;charset=utf-8' });
}

export const PLAYGROUND_SCENARIOS: readonly PlaygroundScenario[] = [
  {
    id: 'simple-contacts',
    name: 'Simple Contacts',
    category: 'Simple Schema',
    badge: '8 rows • 3 errors',
    description:
      'Minimal 4-column schema with name, unique email regex, role enum dropdown, and boolean active flag. Ideal starting point.',
    highlights: ['4 Columns', 'Unique Email', 'Enum Dropdown', 'Booleans'],
    schema: simpleContactsSchema as unknown as SheetSchema<ColumnRecord>,
    schemaCode: SIMPLE_CONTACTS_CODE,
    createSampleFile: createSimpleContactsFile,
  },
  {
    id: 'simple-sku',
    name: 'Simple Product SKUs',
    category: 'Simple SKU Schema',
    badge: '10 rows • 4 errors',
    description:
      'Clean everyday SKU catalog testing duplicate SKU codes, currency-stripped prices, integer stock checks, and categories.',
    highlights: ['Unique SKU', 'Currency Parse', 'Integer Stock', 'Category Enum'],
    schema: simpleSkuSchema as unknown as SheetSchema<ColumnRecord>,
    schemaCode: SIMPLE_SKU_CODE,
    createSampleFile: createSimpleSkuFile,
  },
  {
    id: 'complex-sku',
    name: 'Complex SKU Matrix',
    category: 'Complex Schema',
    badge: '12 rows • 7 errors',
    description:
      'Enterprise 11-column SKU matrix with regex SKU format, warehouse enums, dates, net-margin cross-column rule, and stock/status consistency.',
    highlights: ['11 Columns', 'Margin rowRule', 'Status rowRule', 'Regex + Dates'],
    schema: complexSkuSchema as unknown as SheetSchema<ColumnRecord>,
    schemaCode: COMPLEX_SKU_CODE,
    createSampleFile: createComplexSkuFile,
  },
  {
    id: 'bulk-sku-10k',
    name: '10,000-Row SKU Bulk',
    category: 'Scale Benchmark',
    badge: '10k rows • 65 errors',
    description:
      'Generates 10,000 SKU rows in-browser to test non-blocking chunked validation, pagination, jump-to-page, and sub-millisecond O(1) edits.',
    highlights: ['10k SKU Rows', 'Chunked Async', 'O(1) patchCell', 'Jump to Page'],
    schema: simpleSkuSchema as unknown as SheetSchema<ColumnRecord>,
    schemaCode: SIMPLE_SKU_CODE,
    createSampleFile: createBulkSkuBenchmarkFile,
  },
];
