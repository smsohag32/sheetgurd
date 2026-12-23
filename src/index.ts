/**
 * SheetGuard core entrypoint (`sheetguard`).
 *
 * Pure TypeScript, zero DOM/React dependencies, SSR-safe across Node.js, Bun,
 * Deno, Next.js Server Actions, and Web Workers.
 */

export { col } from './core/schema/column.js';
export type {
  BooleanColumnBuilder,
  ColumnKind,
  ColumnMeta,
  ColumnRefineFn,
  ColumnSchema,
  ColumnValidationFailure,
  ColumnValidationResult,
  ColumnValidationSuccess,
  CustomColumnBuilder,
  CustomColumnParser,
  DateColumnBuilder,
  EnumColumnBuilder,
  InferColumnType,
  NumberColumnBuilder,
  StringColumnBuilder,
} from './core/schema/column.js';

export { defineSheetSchema } from './core/schema/defineSheetSchema.js';
export type {
  AnySheetSchema,
  ColumnRecord,
  DatasetRule,
  DatasetRuleContext,
  InferColumns,
  InferSheetRow,
  RowRule,
  RowRuleViolation,
  SheetSchema,
  SheetSchemaConfig,
} from './core/schema/defineSheetSchema.js';

export {
  DEFAULT_DATE_FORMATS,
  excelSerialToUtcDate,
  formatIsoDate,
  parseDateValue,
} from './core/coercer/date.js';
export type { DateFormat } from './core/coercer/date.js';

export {
  normalizeStringValue,
  parseBooleanValue,
  parseNumberValue,
} from './core/coercer/primitives.js';
export type { BooleanCoerceOptions, NumberCoerceOptions } from './core/coercer/primitives.js';

export {
  detectHeaderRowIndex,
  levenshteinDistance,
  normalizeHeaderToken,
  resolveHeaders,
} from './core/parser/headerResolver.js';
export type { ResolveHeadersOptions } from './core/parser/headerResolver.js';

export { DEFAULT_ERROR_MESSAGES, formatErrorMessage } from './core/i18n/messages.js';

export { validateWorkbook } from './core/validator/validateWorkbook.js';
export type {
  PatchCellResult,
  ValidateWorkbookOptions,
  ValidationResult,
} from './core/validator/validateWorkbook.js';

export { csvAdapter, parseCsvText, serializeCsv } from './adapters/csv.adapter.js';
export type { CsvParseOptions, CsvSerializeOptions } from './adapters/csv.adapter.js';
export { xlsxAdapter } from './adapters/xlsx.adapter.js';

export type {
  CellError,
  DatasetRuleError,
  ErrorCode,
  ErrorMessageCatalog,
  ErrorMessageContext,
  ErrorMessageFormatter,
  HeaderDiagnostics,
  HeaderMatchSource,
  HeaderSuggestion,
  ParsedSheet,
  ParseSheetOptions,
  ResolvedHeader,
  RowErrorRecord,
  SparseErrorMap,
  UnmappedHeader,
  ValidationProgress,
  WorkbookAdapter,
  WorkbookInput,
} from './core/types.js';
