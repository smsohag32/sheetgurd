/**
 * Sheet-level schema factory (`defineSheetSchema`) and compile-time row type inference.
 *
 * A SheetSchema is the single source of truth shared by header resolution,
 * chunked validation, template generation, and clean/error exporters.
 */

import type { HeaderDiagnostics } from '../types.js';
import type { ColumnSchema, InferColumnType } from './column.js';

export type ColumnRecord = Record<string, ColumnSchema<unknown, boolean>>;

/**
 * Infers the typed row object produced from a record of column builders.
 */
export type InferColumns<TColumns extends ColumnRecord> = {
  [K in keyof TColumns]: InferColumnType<TColumns[K]>;
};

/**
 * Result returned by a cross-column row rule when validation fails.
 */
export interface RowRuleViolation<TColumnKey extends string = string> {
  /** Target column key where the error should be highlighted. */
  column: TColumnKey;
  message: string;
}

/**
 * Cross-column invariant evaluated for each row after individual column coercions.
 *
 * Declaring `columns` explicitly lets the incremental cell patcher re-run only
 * the rules that depend on the edited column instead of every rule on the schema.
 */
export interface RowRule<TColumns extends ColumnRecord> {
  id: string;
  /** Column keys read by this rule; used for O(1) incremental re-validation. */
  columns: readonly (keyof TColumns & string)[];
  validate: (
    row: Partial<InferColumns<TColumns>>,
    rowIndex: number,
  ) =>
    | RowRuleViolation<keyof TColumns & string>
    | RowRuleViolation<string>
    | readonly RowRuleViolation<string>[]
    | null
    | undefined;
}

/**
 * Context passed to dataset-level aggregate rules after the full sheet is scanned.
 */
export interface DatasetRuleContext {
  rowCount: number;
  validRowCount: number;
  invalidRowCount: number;
  headers: HeaderDiagnostics;
}

/**
 * Aggregate invariant evaluated once across the entire dataset.
 */
export interface DatasetRule {
  id: string;
  validate: (ctx: DatasetRuleContext) => string | null | undefined;
}

/**
 * Configuration object accepted by `defineSheetSchema`.
 */
export interface SheetSchemaConfig<TColumns extends ColumnRecord> {
  id: string;
  sheetName?: string;
  title?: string;
  columns: TColumns;
  rowRules?: readonly RowRule<TColumns>[];
  datasetRules?: readonly DatasetRule[];
}

/**
 * Immutable runtime representation of a spreadsheet schema.
 */
export interface SheetSchema<TColumns extends ColumnRecord = ColumnRecord> {
  readonly id: string;
  readonly sheetName: string;
  readonly title: string;
  readonly columns: TColumns;
  readonly columnKeys: readonly (keyof TColumns & string)[];
  readonly rowRules: readonly RowRule<TColumns>[];
  readonly datasetRules: readonly DatasetRule[];
  /**
   * Reverse index mapping each column key to the row rules that reference it.
   * Precomputed once at schema definition time to keep `patchCell()` fast.
   */
  readonly rowRulesByColumn: ReadonlyMap<string, readonly RowRule<TColumns>[]>;
}

/**
 * Erased SheetSchema alias useful for registries and generic factories returning
 * one of several schemas without manual type casts.
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type AnySheetSchema = SheetSchema<any>;

/**
 * Extracts the strongly-typed row shape from a `defineSheetSchema(...)` instance.
 *
 * @example
 * ```ts
 * type LoanRow = InferSheetRow<typeof loansSchema>;
 * ```
 */
export type InferSheetRow<TSchema> =
  TSchema extends SheetSchema<infer TColumns> ? InferColumns<TColumns> : never;

/**
 * Defines a reusable, strongly-typed spreadsheet schema.
 *
 * Precomputes column keys and the column-to-rowRule dependency index once up front
 * so validation hot loops avoid repeated `Object.keys` allocations.
 */
export function defineSheetSchema<TColumns extends ColumnRecord>(
  config: SheetSchemaConfig<TColumns>,
): SheetSchema<TColumns> {
  const columnKeys = Object.keys(config.columns) as (keyof TColumns & string)[];
  if (columnKeys.length === 0) {
    throw new Error(`Sheet schema "${config.id}" must declare at least one column`);
  }

  const rowRules = config.rowRules ?? [];
  const rowRulesByColumn = new Map<string, RowRule<TColumns>[]>();

  for (const rule of rowRules) {
    for (const colKey of rule.columns) {
      let list = rowRulesByColumn.get(colKey);
      if (!list) {
        list = [];
        rowRulesByColumn.set(colKey, list);
      }
      list.push(rule);
    }
  }

  return Object.freeze({
    id: config.id,
    sheetName: config.sheetName ?? config.id,
    title: config.title ?? config.id,
    columns: config.columns,
    columnKeys: Object.freeze(columnKeys),
    rowRules: Object.freeze([...rowRules]),
    datasetRules: Object.freeze([...(config.datasetRules ?? [])]),
    rowRulesByColumn,
  });
}
