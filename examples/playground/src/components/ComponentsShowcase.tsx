/**
 * Interactive Components Gallery showcasing every exported `sheetguard/ui`
 * component live alongside copyable JSX usage snippets.
 *
 * Components demonstrated:
 * - `<SheetDropzone />` — accessible drag-and-drop uploader + template CTA
 * - `<ColumnMapper />` — fuzzy header mismatch resolver
 * - `<SheetSelect />` — searchable keyboard-accessible dropdown
 * - `<EditHistoryDrawer />` — slide-over audit trail with old -> new diffs & revert
 * - `<SheetGrid />` & `<SheetGuardWorkbench />` — quick link back to Live Playground
 */

import { ArrowRight, CheckCircle2, History, Layers } from 'lucide-react';
import { useState } from 'react';
import { col, defineSheetSchema, type HeaderDiagnostics } from 'sheetguard';
import type { CellEditEntry } from 'sheetguard/react';
import { ColumnMapper, EditHistoryDrawer, SheetDropzone, SheetSelect } from 'sheetguard/ui';
import { CodeBlock } from './CodeBlock';

export interface ComponentsShowcaseProps {
  theme: 'light' | 'dark';
  onOpenPlayground: () => void;
}

const demoMapperSchema = defineSheetSchema({
  id: 'demo-mapper',
  sheetName: 'Products',
  title: 'SKU Catalog',
  columns: {
    sku: col.string().label('SKU Code').required(),
    productName: col.string().label('Product Name').required(),
    category: col.enum(['ELECTRONICS', 'APPAREL', 'HOME'] as const).label('Category').required(),
    price: col.number().label('Price (USD)').required(),
  },
});

const DEMO_DIAGNOSTICS: HeaderDiagnostics = {
  headerRowIndex: 0,
  rawHeaders: ['SKU Code', 'Item Title', 'Catgory', 'Unit Cost'],
  resolved: [{ colIndex: 0, rawHeader: 'SKU Code', columnKey: 'sku', source: 'exact_label' }],
  unmapped: [
    {
      colIndex: 1,
      rawHeader: 'Item Title',
      suggestion: { columnKey: 'productName', label: 'Product Name', distance: 2 },
    },
    {
      colIndex: 2,
      rawHeader: 'Catgory',
      suggestion: { columnKey: 'category', label: 'Category', distance: 1 },
    },
    {
      colIndex: 3,
      rawHeader: 'Unit Cost',
      suggestion: { columnKey: 'price', label: 'Price (USD)', distance: 3 },
    },
  ],
  missingRequired: ['productName', 'category', 'price'],
  indexToColumnKey: new Map([[0, 'sku']]),
  columnKeyToIndex: new Map([['sku', 0]]),
};

const INITIAL_HISTORY: CellEditEntry[] = [
  {
    id: 'demo-1',
    rowIndex: 2,
    colIndex: 2,
    columnKey: 'category',
    columnLabel: 'Category',
    previousValue: 'GADGETS',
    nextValue: 'ELECTRONICS',
    timestamp: Date.now() - 62_000,
  },
  {
    id: 'demo-2',
    rowIndex: 4,
    colIndex: 3,
    columnKey: 'price',
    columnLabel: 'Price (USD)',
    previousValue: '-15',
    nextValue: '15.00',
    timestamp: Date.now() - 28_000,
  },
  {
    id: 'demo-3',
    rowIndex: 5,
    colIndex: 4,
    columnKey: 'stock',
    columnLabel: 'Stock Qty',
    previousValue: '14.5',
    nextValue: '15',
    timestamp: Date.now() - 8_000,
  },
];

export function ComponentsShowcase({ theme, onOpenPlayground }: ComponentsShowcaseProps) {
  const [droppedFileName, setDroppedFileName] = useState<string | null>(null);
  const [templateNotice, setTemplateNotice] = useState(false);
  const [mappedResult, setMappedResult] = useState<Record<number, string> | null>(null);
  const [selectedCategory, setSelectedCategory] = useState('ELECTRONICS');
  const [drawerOpen, setDrawerOpen] = useState(false);
  const [historyEntries, setHistoryEntries] = useState<CellEditEntry[]>(INITIAL_HISTORY);

  return (
    <div className="pg-container">
      <div className="pg-shortcuts-header">
        <div>
          <div className="pg-eyebrow">
            <Layers size={13} />
            <span>sheetguard/ui Component Library</span>
          </div>
          <h1 className="pg-hero-title">Composable, Theme-Adaptive UI Primitives</h1>
          <p className="pg-hero-subtitle">
            Every component adapts automatically to your Light/Dark CSS variables, supports
            per-slot <code>classNames</code>, or strips styles cleanly with <code>unstyled</code>.
          </p>
        </div>
        <button type="button" className="pg-btn pg-btn-primary" onClick={onOpenPlayground}>
          <span>See All in Live Workbench</span>
          <ArrowRight size={14} />
        </button>
      </div>

      <div className="pg-comp-grid">
        {/* 1. SheetDropzone */}
        <article className="pg-comp-card">
          <div className="pg-comp-head">
            <div>
              <span className="pg-step-badge">&lt;SheetDropzone /&gt;</span>
              <h2 className="pg-comp-title">Drag &amp; Drop File Uploader</h2>
            </div>
            <span className="pg-tag">sheetguard/ui</span>
          </div>
          <p className="pg-comp-desc">
            Accessible drag-and-drop uploader for <code>.xlsx</code>, <code>.xls</code>, and{' '}
            <code>.csv</code> with an optional one-click template download button.
          </p>
          <div className="pg-comp-preview" data-sg-theme={theme}>
            <SheetDropzone
              theme={theme}
              onFileSelect={(file) => setDroppedFileName(`${file.name} (${file.size.toLocaleString()} B)`)}
              onDownloadTemplate={() => {
                setTemplateNotice(true);
                window.setTimeout(() => setTemplateNotice(false), 2200);
              }}
            />
            {droppedFileName && (
              <div className="pg-inline-feedback">
                <CheckCircle2 size={14} /> Selected file: <strong>{droppedFileName}</strong>
              </div>
            )}
            {templateNotice && (
              <div className="pg-inline-feedback">
                <CheckCircle2 size={14} /> <code>onDownloadTemplate()</code> triggered!
              </div>
            )}
          </div>
          <CodeBlock
            title="SheetDropzone.tsx"
            language="tsx"
            code={`import { SheetDropzone } from 'sheetguard/ui';

<SheetDropzone
  onFileSelect={(file) => validateFile(file)}
  onDownloadTemplate={() => downloadTemplate()}
/>`}
          />
        </article>

        {/* 2. SheetSelect */}
        <article className="pg-comp-card">
          <div className="pg-comp-head">
            <div>
              <span className="pg-step-badge">&lt;SheetSelect /&gt;</span>
              <h2 className="pg-comp-title">Searchable Spreadsheet Dropdown</h2>
            </div>
            <span className="pg-tag">sheetguard/ui</span>
          </div>
          <p className="pg-comp-desc">
            Zero-dependency searchable select with keyboard navigation, used automatically for
            <code>col.enum()</code> cells and header mapping.
          </p>
          <div className="pg-comp-preview" data-sg-theme={theme}>
            <div style={{ maxWidth: 320 }}>
              <SheetSelect
                value={selectedCategory}
                searchable
                placeholder="Select a category..."
                options={[
                  { value: 'ELECTRONICS', label: 'Electronics', meta: 'Col C' },
                  { value: 'APPAREL', label: 'Apparel & Fashion', meta: 'Col C' },
                  { value: 'HOME', label: 'Home & Living', meta: 'Col C' },
                  { value: 'ACCESSORIES', label: 'Accessories', meta: 'Col C' },
                  { value: 'BEAUTY', label: 'Beauty & Care', meta: 'Col C' },
                ]}
                onChange={setSelectedCategory}
              />
            </div>
            <div className="pg-inline-feedback">
              Selected value: <code>{selectedCategory}</code>
            </div>
          </div>
          <CodeBlock
            title="SheetSelect.tsx"
            language="tsx"
            code={`import { SheetSelect } from 'sheetguard/ui';

<SheetSelect
  searchable
  value={value}
  options={[{ value: 'ELECTRONICS', label: 'Electronics' }]}
  onChange={setValue}
/>`}
          />
        </article>

        {/* 3. ColumnMapper */}
        <article className="pg-comp-card pg-comp-card-wide">
          <div className="pg-comp-head">
            <div>
              <span className="pg-step-badge">&lt;ColumnMapper /&gt;</span>
              <h2 className="pg-comp-title">Fuzzy Header Mismatch Resolver</h2>
            </div>
            <span className="pg-tag">Levenshtein Auto-Suggest</span>
          </div>
          <p className="pg-comp-desc">
            Automatically appears when an uploaded spreadsheet has renamed or typoed headers (like{' '}
            <code>Catgory</code> → <code>Category</code>) and lets users map columns in 2 clicks.
          </p>
          <div className="pg-comp-preview" data-sg-theme={theme}>
            <ColumnMapper
              schema={demoMapperSchema}
              diagnostics={DEMO_DIAGNOSTICS}
              theme={theme}
              onApplyMapping={(mapping) => setMappedResult(mapping)}
            />
            {mappedResult && (
              <div className="pg-inline-feedback">
                <CheckCircle2 size={14} /> Applied mapping:{' '}
                <code>{JSON.stringify(mappedResult)}</code>
              </div>
            )}
          </div>
          <CodeBlock
            title="ColumnMapper.tsx"
            language="tsx"
            code={`import { ColumnMapper } from 'sheetguard/ui';

<ColumnMapper
  schema={skuSchema}
  diagnostics={result.headers}
  onApplyMapping={(mapping) => patchColumnMapping(mapping)}
/>`}
          />
        </article>

        {/* 4. EditHistoryDrawer */}
        <article className="pg-comp-card pg-comp-card-wide">
          <div className="pg-comp-head">
            <div>
              <span className="pg-step-badge">&lt;EditHistoryDrawer /&gt;</span>
              <h2 className="pg-comp-title">Slide-Over Edit Audit &amp; Revert Drawer</h2>
            </div>
            <span className="pg-tag">Undo / Per-Edit Revert</span>
          </div>
          <p className="pg-comp-desc">
            Displays every inline cell edit with timestamps, <code>old → new</code> visual diffs,
            <strong> Undo Last</strong>, and one-click individual <strong>Revert</strong>.
          </p>
          <div className="pg-comp-preview pg-comp-preview-row" data-sg-theme={theme}>
            <button
              type="button"
              className="pg-btn pg-btn-primary"
              onClick={() => setDrawerOpen(true)}
            >
              <History size={14} />
              <span>Open Edit History Drawer ({historyEntries.length} edits)</span>
            </button>
            {historyEntries.length < INITIAL_HISTORY.length && (
              <button
                type="button"
                className="pg-btn"
                onClick={() => setHistoryEntries(INITIAL_HISTORY)}
              >
                Restore Sample Edits
              </button>
            )}
          </div>
          <CodeBlock
            title="EditHistoryDrawer.tsx"
            language="tsx"
            code={`import { EditHistoryDrawer } from 'sheetguard/ui';

<EditHistoryDrawer
  open={open}
  onClose={() => setOpen(false)}
  entries={editHistory}
  onRevertEdit={(id) => revertEdit(id)}
  onUndoLast={canUndo ? undo : undefined}
/>`}
          />
        </article>
      </div>

      <EditHistoryDrawer
        open={drawerOpen}
        onClose={() => setDrawerOpen(false)}
        entries={historyEntries}
        theme={theme}
        onRevertEdit={(id) => setHistoryEntries((prev) => prev.filter((item) => item.id !== id))}
        onUndoLast={
          historyEntries.length > 0
            ? () => setHistoryEntries((prev) => prev.slice(0, -1))
            : undefined
        }
      />
    </div>
  );
}
