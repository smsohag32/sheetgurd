/**
 * Public entrypoint for `sheetguard/ui` (Next.js App Router `'use client'` safe).
 *
 * Consumers can opt into the default theme with `import 'sheetguard/ui/styles.css'`,
 * override `--sg-*` CSS custom properties, pass `classNames`/`styles` slots, or
 * enable `unstyled` mode for full Tailwind / shadcn control.
 */

export { SheetExcelEditor } from './SheetExcelEditor.js';
export type {
  SheetExcelEditorContext,
  SheetExcelEditorProps,
} from './SheetExcelEditor.js';

export { SheetGuardWorkbench } from './SheetGuardWorkbench.js';
export type { SheetGuardWorkbenchProps } from './SheetGuardWorkbench.js';

export { SheetDropzone } from './SheetDropzone.js';
export type { SheetDropzoneProps } from './SheetDropzone.js';

export { ColumnMapper } from './ColumnMapper.js';
export type { ColumnMapperProps } from './ColumnMapper.js';

export { SheetGrid } from './SheetGrid.js';
export type { GridFilterMode, SheetGridProps } from './SheetGrid.js';

export { EditHistoryDrawer } from './EditHistoryDrawer.js';
export type { EditHistoryDrawerProps } from './EditHistoryDrawer.js';

export { SheetSelect } from './SheetSelect.js';
export type { SheetSelectOption, SheetSelectProps } from './SheetSelect.js';

export { cx, slotProps } from './types.js';
export type {
  SheetGuardClassNames,
  SheetGuardSlot,
  SheetGuardStyles,
  SheetGuardStylingProps,
} from './types.js';
