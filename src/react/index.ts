/**
 * Public entrypoint for `sheetguard/react` (Next.js App Router `'use client'` safe).
 */

export { useSheetValidator } from './useSheetValidator.js';
export type {
  CellEditEntry,
  UseSheetValidatorOptions,
  ValidatorStatus,
} from './useSheetValidator.js';

export {
  createSheetStagingStore,
  sheetStagingStore,
  useSheetStaging,
} from './useSheetStaging.js';
export type { SheetStagingStore, StagedSheetEntry } from './useSheetStaging.js';
