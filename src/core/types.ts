/**
 * Core domain types shared across the schema DSL, parser, validator, and I/O adapters.
 *
 * Kept strictly runtime-agnostic (zero DOM or framework dependencies) so the same
 * contracts work in Node.js server actions, Web Workers, and browser bundles.
 */

/**
 * Deterministic machine-readable codes emitted for every cell validation failure.
 * Consumers can branch on these codes for analytics, UI badges, or i18n overrides
 * without coupling to English error prose.
 */
export type ErrorCode =
  | 'REQUIRED'
  | 'INVALID_STRING'
  | 'MIN_LENGTH'
  | 'MAX_LENGTH'
  | 'PATTERN_MISMATCH'
  | 'INVALID_NUMBER'
  | 'NOT_INTEGER'
  | 'MIN_VALUE'
  | 'MAX_VALUE'
  | 'INVALID_DATE'
  | 'DATE_BEFORE_MIN'
  | 'DATE_AFTER_MAX'
  | 'INVALID_BOOLEAN'
  | 'ENUM_MISMATCH'
  | 'DUPLICATE_VALUE'
  | 'ROW_RULE_FAILED'
  | 'CUSTOM_ERROR';

/**
 * Structured error attached to a single cell in the parsed matrix.
 */
export interface CellError {
  code: ErrorCode;
  message: string;
  /** 0-based index into the data rows matrix (excludes the header row). */
  rowIndex: number;
  /** 0-based index into the parsed file's header array. */
  colIndex: number;
  /** Canonical column key defined on the schema. */
  columnKey: string;
  /** Raw string value as read from the file or patched by the user. */
  rawValue: string;
  /** Set when the error originated from a cross-column row rule. */
  ruleId?: string;
}

/**
 * Maps a 0-based matrix column index to its active CellError.
 */
export type RowErrorRecord = Record<number, CellError>;

/**
 * Sparse storage for validation errors keyed by 0-based data row index.
 *
 * Valid rows are omitted from the map entirely so clean 500k-row sheets allocate
 * zero error objects on the V8 heap.
 */
export type SparseErrorMap = Map<number, RowErrorRecord>;

/**
 * Indicates how a file header was matched to a schema column.
 */
export type HeaderMatchSource = 'exact_key' | 'exact_label' | 'alias' | 'manual';

/**
 * Fuzzy-match candidate surfaced when an uploaded header does not match any
 * known key, label, or alias.
 */
export interface HeaderSuggestion {
  columnKey: string;
  label: string;
  /** Levenshtein edit distance on the normalized header strings. */
  distance: number;
}

/**
 * A file header that successfully mapped to a schema column.
 */
export interface ResolvedHeader {
  rawHeader: string;
  colIndex: number;
  columnKey: string;
  source: HeaderMatchSource;
}

/**
 * A file header that could not be mapped automatically.
 */
export interface UnmappedHeader {
  rawHeader: string;
  colIndex: number;
  suggestion?: HeaderSuggestion;
}

/**
 * Full diagnostic report produced by the header resolver.
 * Gives UI consumers everything needed to render an interactive column-mapper.
 */
export interface HeaderDiagnostics {
  /** 0-based row index in the worksheet where the table headers were detected. */
  headerRowIndex: number;
  rawHeaders: string[];
  resolved: ResolvedHeader[];
  /** Canonical keys of required schema columns absent from the uploaded file. */
  missingRequired: string[];
  unmapped: UnmappedHeader[];
  /** Fast O(1) lookup from schema column key -> 0-based file column index. */
  columnKeyToIndex: Map<string, number>;
  /** Reverse lookup from 0-based file column index -> schema column key. */
  indexToColumnKey: Map<number, string>;
}

/**
 * Progress snapshot emitted during chunked validation.
 */
export interface ValidationProgress {
  phase: 'parsing' | 'validating' | 'complete';
  processedRows: number;
  totalRows: number;
  /** Integer percentage in [0, 100]. */
  percent: number;
  /** Running count of failing cells discovered so far. */
  errorCells: number;
}

/**
 * Error emitted by a dataset-level aggregate rule (e.g., empty file, row limit).
 */
export interface DatasetRuleError {
  ruleId: string;
  message: string;
}

/**
 * Supported raw input types accepted by `validateWorkbook` and adapters.
 */
export type WorkbookInput = File | Blob | ArrayBuffer | Uint8Array | string;

/**
 * Compact 2D matrix produced by any WorkbookAdapter.
 *
 * Storing rows as `string[][]` instead of `Record<string, unknown>[]` avoids
 * duplicating property keys hundreds of thousands of times in V8 memory.
 */
export interface ParsedSheet {
  sheetName: string;
  headers: string[];
  rows: string[][];
}

/**
 * Options forwarded to a WorkbookAdapter when reading multi-sheet workbooks.
 */
export interface ParseSheetOptions {
  /** Target worksheet name; takes precedence over `sheetIndex` when provided. */
  sheetName?: string;
  /** 0-based worksheet index fallback (defaults to 0). */
  sheetIndex?: number;
}

/**
 * Pluggable I/O contract for reading spreadsheets into the canonical matrix format.
 * Decouples the core validation engine from SheetJS, ExcelJS, or custom parsers.
 */
export interface WorkbookAdapter {
  readonly name: string;
  readonly extensions: readonly string[];
  parse(input: WorkbookInput, options?: ParseSheetOptions): Promise<ParsedSheet> | ParsedSheet;
}

/**
 * Context payload passed to i18n error message formatters.
 */
export interface ErrorMessageContext {
  columnKey: string;
  label: string;
  rawValue: string;
  min?: number | string;
  max?: number | string;
  allowedValues?: readonly string[];
  formats?: readonly string[];
  duplicateRowIndex?: number;
}

/**
 * Formatter function or static template string for a given ErrorCode.
 */
export type ErrorMessageFormatter = string | ((ctx: ErrorMessageContext) => string);

/**
 * Partial or full dictionary of localized/customized error messages keyed by ErrorCode.
 */
export type ErrorMessageCatalog = Partial<Record<ErrorCode, ErrorMessageFormatter>>;
