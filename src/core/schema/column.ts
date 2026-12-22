/**
 * Fluent, immutable column schema builders (`col.*`) and per-cell validation logic.
 *
 * Every chaining method returns a fresh builder instance rather than mutating in place,
 * allowing callers to safely share base column definitions (e.g. a reusable currency
 * or ISO-date column) across multiple schemas without cross-contamination.
 */

import {
  DEFAULT_DATE_FORMATS,
  formatIsoDate,
  parseDateValue,
  type DateFormat,
} from '../coercer/date.js';
import {
  normalizeStringValue,
  parseBooleanValue,
  parseNumberValue,
  type BooleanCoerceOptions,
  type NumberCoerceOptions,
} from '../coercer/primitives.js';
import { formatErrorMessage } from '../i18n/messages.js';
import type { ErrorCode, ErrorMessageCatalog } from '../types.js';

export type ColumnKind = 'string' | 'number' | 'integer' | 'date' | 'boolean' | 'enum' | 'custom';

export type ColumnRefineFn<TValue> = (value: TValue) => string | null | undefined;

export interface ColumnValidationSuccess<TValue> {
  ok: true;
  value: TValue;
  /**
   * Normalized string key used by the dataset uniqueness index when `unique` is enabled.
   * Omitted for blank optional cells so multiple empty cells do not collide as duplicates.
   */
  uniqueKey?: string;
}

export interface ColumnValidationFailure {
  ok: false;
  code: ErrorCode;
  message: string;
}

export type ColumnValidationResult<TValue> =
  | ColumnValidationSuccess<TValue>
  | ColumnValidationFailure;

export interface BaseColumnConfig<TValue> {
  kind: ColumnKind;
  label?: string;
  description?: string;
  aliases: readonly string[];
  required: boolean;
  unique: boolean;
  example?: string | number | boolean;
  refiners: readonly ColumnRefineFn<TValue>[];
}

export interface StringColumnConfig extends BaseColumnConfig<string> {
  kind: 'string';
  trim: boolean;
  minLength?: number;
  maxLength?: number;
  pattern?: RegExp;
  patternMessage?: string;
}

export interface NumberColumnConfig extends BaseColumnConfig<number> {
  kind: 'number' | 'integer';
  coerce: NumberCoerceOptions;
  min?: number;
  max?: number;
}

export interface DateColumnConfig extends BaseColumnConfig<Date> {
  kind: 'date';
  formats: readonly DateFormat[];
  min?: Date;
  max?: Date;
}

export interface BooleanColumnConfig extends BaseColumnConfig<boolean> {
  kind: 'boolean';
  coerce: BooleanCoerceOptions;
}

export interface EnumColumnConfig<TValue extends string> extends BaseColumnConfig<TValue> {
  kind: 'enum';
  values: readonly TValue[];
  caseInsensitive: boolean;
}

export type CustomColumnParser<TValue> = (
  rawValue: string,
) => { ok: true; value: TValue } | { ok: false; message: string; code?: ErrorCode };

export interface CustomColumnConfig<TValue> extends BaseColumnConfig<TValue> {
  kind: 'custom';
  parse: CustomColumnParser<TValue>;
}

/**
 * Covariant read-only metadata view exposed on every `ColumnSchema`.
 * Omits contravariant callbacks (`refiners`, `parse`) so concrete column builders
 * remain assignable to `ColumnSchema<unknown, boolean>` under strict TypeScript.
 */
export interface ColumnMeta {
  readonly kind: ColumnKind;
  readonly label?: string;
  readonly description?: string;
  readonly aliases: readonly string[];
  readonly required: boolean;
  readonly unique: boolean;
  readonly example?: string | number | boolean;
  readonly values?: readonly string[];
  readonly formats?: readonly DateFormat[];
  readonly min?: number | Date;
  readonly max?: number | Date;
  readonly minLength?: number;
  readonly maxLength?: number;
}

/**
 * Runtime contract implemented by every `col.*` builder.
 */
export interface ColumnSchema<TValue = unknown, TRequired extends boolean = boolean> {
  /** Phantom type markers used solely for compile-time inference. */
  readonly _valueType?: TValue;
  readonly _requiredType?: TRequired;
  readonly config: ColumnMeta;
  validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? TValue : TValue | undefined>;
}

/**
 * Extracts the TypeScript value type produced by a column schema.
 */
export type InferColumnType<TCol> =
  TCol extends ColumnSchema<infer TValue, infer TRequired>
    ? TRequired extends true
      ? TValue
      : TValue | undefined
    : never;

function runRefiners<TValue>(
  value: TValue,
  refiners: readonly ColumnRefineFn<TValue>[],
): ColumnValidationFailure | null {
  for (const refine of refiners) {
    const errorMessage = refine(value);
    if (errorMessage) {
      return { ok: false, code: 'CUSTOM_ERROR', message: errorMessage };
    }
  }
  return null;
}

function isBlankCell(rawValue: string): boolean {
  return rawValue.trim().length === 0;
}

/**
 * Shared immutable base class providing metadata, requiredness, uniqueness, and
 * custom refinement chaining across all column types.
 */
abstract class BaseColumnBuilder<
  TValue,
  TRequired extends boolean,
  TConfig extends BaseColumnConfig<TValue>,
> implements ColumnSchema<TValue, TRequired>
{
  declare readonly _valueType?: TValue;
  declare readonly _requiredType?: TRequired;
  readonly config: TConfig;

  constructor(config: TConfig) {
    this.config = config;
  }

  protected abstract clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<TConfig>,
  ): BaseColumnBuilder<TValue, TNextRequired, TConfig>;

  /** Human-friendly header label used in error messages and generated templates. */
  label(text: string): this {
    return this.clone({ label: text } as Partial<TConfig>) as this;
  }

  /** Optional column description rendered in template instruction sheets. */
  description(text: string): this {
    return this.clone({ description: text } as Partial<TConfig>) as this;
  }

  /** Alternative header names accepted during automatic header resolution. */
  aliases(names: readonly string[]): this {
    return this.clone({
      aliases: [...this.config.aliases, ...names],
    } as unknown as Partial<TConfig>) as this;
  }

  /** Marks this column as mandatory; blank cells fail with `REQUIRED`. */
  required(): BaseColumnBuilder<TValue, true, TConfig> {
    return this.clone<true>({ required: true } as Partial<TConfig>);
  }

  /** Marks this column as optional; blank cells resolve to `undefined`. */
  optional(): BaseColumnBuilder<TValue, false, TConfig> {
    return this.clone<false>({ required: false } as Partial<TConfig>);
  }

  /** Enforces dataset-wide uniqueness across all non-empty rows. */
  unique(): this {
    return this.clone({ unique: true } as Partial<TConfig>) as this;
  }

  /** Sample value rendered in generated `.xlsx` templates. */
  example(sample: string | number | boolean): this {
    return this.clone({ example: sample } as Partial<TConfig>) as this;
  }

  /** Attaches a post-coercion custom check returning an error string or `null`. */
  refine(fn: ColumnRefineFn<TValue>): this {
    return this.clone({
      refiners: [...this.config.refiners, fn],
    } as unknown as Partial<TConfig>) as this;
  }

  abstract validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? TValue : TValue | undefined>;
}

/**
 * Builder for string/text columns (`col.string()`).
 */
export class StringColumnBuilder<
  TRequired extends boolean = false,
> extends BaseColumnBuilder<string, TRequired, StringColumnConfig> {
  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<StringColumnConfig>,
  ): StringColumnBuilder<TNextRequired> {
    return new StringColumnBuilder<TNextRequired>({ ...this.config, ...patch });
  }

  override required(): StringColumnBuilder<true> {
    return this.clone<true>({ required: true });
  }

  override optional(): StringColumnBuilder<false> {
    return this.clone<false>({ required: false });
  }

  /** Trims leading and trailing whitespace before length/pattern checks. */
  trim(): StringColumnBuilder<TRequired> {
    return this.clone({ trim: true });
  }

  minLength(length: number): StringColumnBuilder<TRequired> {
    return this.clone({ minLength: length });
  }

  maxLength(length: number): StringColumnBuilder<TRequired> {
    return this.clone({ maxLength: length });
  }

  pattern(regex: RegExp, customMessage?: string): StringColumnBuilder<TRequired> {
    return this.clone({ pattern: regex, patternMessage: customMessage });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? string : string | undefined> {
    const label = this.config.label ?? columnKey;
    const normalized = normalizeStringValue(rawValue, this.config.trim);

    if (isBlankCell(normalized)) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return { ok: true, value: undefined as TRequired extends true ? string : string | undefined };
    }

    if (this.config.minLength !== undefined && normalized.length < this.config.minLength) {
      return {
        ok: false,
        code: 'MIN_LENGTH',
        message: formatErrorMessage(
          'MIN_LENGTH',
          { columnKey, label, rawValue, min: this.config.minLength },
          messages,
        ),
      };
    }

    if (this.config.maxLength !== undefined && normalized.length > this.config.maxLength) {
      return {
        ok: false,
        code: 'MAX_LENGTH',
        message: formatErrorMessage(
          'MAX_LENGTH',
          { columnKey, label, rawValue, max: this.config.maxLength },
          messages,
        ),
      };
    }

    if (this.config.pattern && !this.config.pattern.test(normalized)) {
      return {
        ok: false,
        code: 'PATTERN_MISMATCH',
        message:
          this.config.patternMessage ??
          formatErrorMessage('PATTERN_MISMATCH', { columnKey, label, rawValue }, messages),
      };
    }

    const refineFailure = runRefiners(normalized, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: normalized,
      uniqueKey: this.config.unique ? normalized : undefined,
    };
  }
}

/**
 * Builder for floating-point and integer numeric columns (`col.number()`, `col.integer()`).
 */
export class NumberColumnBuilder<
  TRequired extends boolean = false,
> extends BaseColumnBuilder<number, TRequired, NumberColumnConfig> {
  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<NumberColumnConfig>,
  ): NumberColumnBuilder<TNextRequired> {
    return new NumberColumnBuilder<TNextRequired>({ ...this.config, ...patch });
  }

  override required(): NumberColumnBuilder<true> {
    return this.clone<true>({ required: true });
  }

  override optional(): NumberColumnBuilder<false> {
    return this.clone<false>({ required: false });
  }

  min(value: number): NumberColumnBuilder<TRequired> {
    return this.clone({ min: value });
  }

  max(value: number): NumberColumnBuilder<TRequired> {
    return this.clone({ max: value });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? number : number | undefined> {
    const label = this.config.label ?? columnKey;

    if (isBlankCell(rawValue)) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return { ok: true, value: undefined as TRequired extends true ? number : number | undefined };
    }

    const parsed = parseNumberValue(rawValue, this.config.coerce);
    if (parsed === null) {
      return {
        ok: false,
        code: 'INVALID_NUMBER',
        message: formatErrorMessage('INVALID_NUMBER', { columnKey, label, rawValue }, messages),
      };
    }

    if (this.config.kind === 'integer' && !Number.isInteger(parsed)) {
      return {
        ok: false,
        code: 'NOT_INTEGER',
        message: formatErrorMessage('NOT_INTEGER', { columnKey, label, rawValue }, messages),
      };
    }

    if (this.config.min !== undefined && parsed < this.config.min) {
      return {
        ok: false,
        code: 'MIN_VALUE',
        message: formatErrorMessage(
          'MIN_VALUE',
          { columnKey, label, rawValue, min: this.config.min },
          messages,
        ),
      };
    }

    if (this.config.max !== undefined && parsed > this.config.max) {
      return {
        ok: false,
        code: 'MAX_VALUE',
        message: formatErrorMessage(
          'MAX_VALUE',
          { columnKey, label, rawValue, max: this.config.max },
          messages,
        ),
      };
    }

    const refineFailure = runRefiners(parsed, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: parsed,
      uniqueKey: this.config.unique ? String(parsed) : undefined,
    };
  }
}

/**
 * Builder for calendar date columns (`col.date()`).
 */
export class DateColumnBuilder<
  TRequired extends boolean = false,
> extends BaseColumnBuilder<Date, TRequired, DateColumnConfig> {
  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<DateColumnConfig>,
  ): DateColumnBuilder<TNextRequired> {
    return new DateColumnBuilder<TNextRequired>({ ...this.config, ...patch });
  }

  override required(): DateColumnBuilder<true> {
    return this.clone<true>({ required: true });
  }

  override optional(): DateColumnBuilder<false> {
    return this.clone<false>({ required: false });
  }

  /** Minimum inclusive date (accepts a `Date` or `YYYY-MM-DD` string). */
  min(value: Date | string): DateColumnBuilder<TRequired> {
    const resolved = typeof value === 'string' ? parseDateValue(value, ['YYYY-MM-DD', 'ISO']) : value;
    if (!resolved) {
      throw new Error(`Invalid min date boundary: "${String(value)}"`);
    }
    return this.clone({ min: resolved });
  }

  /** Maximum inclusive date (accepts a `Date` or `YYYY-MM-DD` string). */
  max(value: Date | string): DateColumnBuilder<TRequired> {
    const resolved = typeof value === 'string' ? parseDateValue(value, ['YYYY-MM-DD', 'ISO']) : value;
    if (!resolved) {
      throw new Error(`Invalid max date boundary: "${String(value)}"`);
    }
    return this.clone({ max: resolved });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? Date : Date | undefined> {
    const label = this.config.label ?? columnKey;

    if (isBlankCell(rawValue)) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return { ok: true, value: undefined as TRequired extends true ? Date : Date | undefined };
    }

    const parsed = parseDateValue(rawValue, this.config.formats);
    if (parsed === null) {
      return {
        ok: false,
        code: 'INVALID_DATE',
        message: formatErrorMessage(
          'INVALID_DATE',
          { columnKey, label, rawValue, formats: this.config.formats },
          messages,
        ),
      };
    }

    if (this.config.min && parsed.getTime() < this.config.min.getTime()) {
      return {
        ok: false,
        code: 'DATE_BEFORE_MIN',
        message: formatErrorMessage(
          'DATE_BEFORE_MIN',
          { columnKey, label, rawValue, min: formatIsoDate(this.config.min) },
          messages,
        ),
      };
    }

    if (this.config.max && parsed.getTime() > this.config.max.getTime()) {
      return {
        ok: false,
        code: 'DATE_AFTER_MAX',
        message: formatErrorMessage(
          'DATE_AFTER_MAX',
          { columnKey, label, rawValue, max: formatIsoDate(this.config.max) },
          messages,
        ),
      };
    }

    const refineFailure = runRefiners(parsed, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: parsed,
      uniqueKey: this.config.unique ? formatIsoDate(parsed) : undefined,
    };
  }
}

/**
 * Builder for boolean columns (`col.boolean()`).
 */
export class BooleanColumnBuilder<
  TRequired extends boolean = false,
> extends BaseColumnBuilder<boolean, TRequired, BooleanColumnConfig> {
  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<BooleanColumnConfig>,
  ): BooleanColumnBuilder<TNextRequired> {
    return new BooleanColumnBuilder<TNextRequired>({ ...this.config, ...patch });
  }

  override required(): BooleanColumnBuilder<true> {
    return this.clone<true>({ required: true });
  }

  override optional(): BooleanColumnBuilder<false> {
    return this.clone<false>({ required: false });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? boolean : boolean | undefined> {
    const label = this.config.label ?? columnKey;

    if (isBlankCell(rawValue)) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return {
        ok: true,
        value: undefined as TRequired extends true ? boolean : boolean | undefined,
      };
    }

    const parsed = parseBooleanValue(rawValue, this.config.coerce);
    if (parsed === null) {
      return {
        ok: false,
        code: 'INVALID_BOOLEAN',
        message: formatErrorMessage('INVALID_BOOLEAN', { columnKey, label, rawValue }, messages),
      };
    }

    const refineFailure = runRefiners(parsed, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: parsed,
      uniqueKey: this.config.unique ? String(parsed) : undefined,
    };
  }
}

/**
 * Builder for fixed-vocabulary enum columns (`col.enum([...])`).
 * Always normalizes matched values back to the canonical literal defined in `values`.
 */
export class EnumColumnBuilder<
  TValue extends string,
  TRequired extends boolean = false,
> extends BaseColumnBuilder<TValue, TRequired, EnumColumnConfig<TValue>> {
  private readonly lookupMap: Map<string, TValue>;

  constructor(config: EnumColumnConfig<TValue>) {
    super(config);
    this.lookupMap = new Map();
    for (const val of config.values) {
      const key = config.caseInsensitive ? val.toLowerCase() : val;
      this.lookupMap.set(key, val);
    }
  }

  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<EnumColumnConfig<TValue>>,
  ): EnumColumnBuilder<TValue, TNextRequired> {
    return new EnumColumnBuilder<TValue, TNextRequired>({ ...this.config, ...patch });
  }

  override required(): EnumColumnBuilder<TValue, true> {
    return this.clone<true>({ required: true });
  }

  override optional(): EnumColumnBuilder<TValue, false> {
    return this.clone<false>({ required: false });
  }

  /** Matches enum values ignoring ASCII case while returning the canonical casing. */
  caseInsensitive(): EnumColumnBuilder<TValue, TRequired> {
    return this.clone({ caseInsensitive: true });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? TValue : TValue | undefined> {
    const label = this.config.label ?? columnKey;
    const trimmed = rawValue.trim();

    if (trimmed.length === 0) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return {
        ok: true,
        value: undefined as TRequired extends true ? TValue : TValue | undefined,
      };
    }

    const lookupKey = this.config.caseInsensitive ? trimmed.toLowerCase() : trimmed;
    const canonical = this.lookupMap.get(lookupKey);

    if (canonical === undefined) {
      return {
        ok: false,
        code: 'ENUM_MISMATCH',
        message: formatErrorMessage(
          'ENUM_MISMATCH',
          { columnKey, label, rawValue, allowedValues: this.config.values },
          messages,
        ),
      };
    }

    const refineFailure = runRefiners(canonical, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: canonical,
      uniqueKey: this.config.unique ? canonical : undefined,
    };
  }
}

/**
 * Builder for user-supplied custom parsers (`col.custom(parseFn)`), enabling
 * seamless interop with Zod, Valibot, or domain-specific value objects.
 */
export class CustomColumnBuilder<
  TValue,
  TRequired extends boolean = false,
> extends BaseColumnBuilder<TValue, TRequired, CustomColumnConfig<TValue>> {
  protected override clone<TNextRequired extends boolean = TRequired>(
    patch: Partial<CustomColumnConfig<TValue>>,
  ): CustomColumnBuilder<TValue, TNextRequired> {
    return new CustomColumnBuilder<TValue, TNextRequired>({ ...this.config, ...patch });
  }

  override required(): CustomColumnBuilder<TValue, true> {
    return this.clone<true>({ required: true });
  }

  override optional(): CustomColumnBuilder<TValue, false> {
    return this.clone<false>({ required: false });
  }

  override validateCell(
    rawValue: string,
    columnKey: string,
    messages?: ErrorMessageCatalog,
  ): ColumnValidationResult<TRequired extends true ? TValue : TValue | undefined> {
    const label = this.config.label ?? columnKey;

    if (isBlankCell(rawValue)) {
      if (this.config.required) {
        return {
          ok: false,
          code: 'REQUIRED',
          message: formatErrorMessage('REQUIRED', { columnKey, label, rawValue }, messages),
        };
      }
      return {
        ok: true,
        value: undefined as TRequired extends true ? TValue : TValue | undefined,
      };
    }

    const parsed = this.config.parse(rawValue);
    if (!parsed.ok) {
      return {
        ok: false,
        code: parsed.code ?? 'CUSTOM_ERROR',
        message: parsed.message,
      };
    }

    const refineFailure = runRefiners(parsed.value, this.config.refiners);
    if (refineFailure) {
      return refineFailure;
    }

    return {
      ok: true,
      value: parsed.value,
      uniqueKey: this.config.unique ? rawValue.trim() : undefined,
    };
  }
}

/**
 * Entrypoint namespace for declaring strongly-typed spreadsheet columns.
 */
export const col = {
  string(): StringColumnBuilder<false> {
    return new StringColumnBuilder<false>({
      kind: 'string',
      aliases: [],
      required: false,
      unique: false,
      trim: false,
      refiners: [],
    });
  },

  number(options: NumberCoerceOptions = {}): NumberColumnBuilder<false> {
    return new NumberColumnBuilder<false>({
      kind: 'number',
      aliases: [],
      required: false,
      unique: false,
      coerce: options,
      refiners: [],
    });
  },

  integer(options: NumberCoerceOptions = {}): NumberColumnBuilder<false> {
    return new NumberColumnBuilder<false>({
      kind: 'integer',
      aliases: [],
      required: false,
      unique: false,
      coerce: options,
      refiners: [],
    });
  },

  date(options: { formats?: readonly DateFormat[] } = {}): DateColumnBuilder<false> {
    return new DateColumnBuilder<false>({
      kind: 'date',
      aliases: [],
      required: false,
      unique: false,
      formats: options.formats ?? DEFAULT_DATE_FORMATS,
      refiners: [],
    });
  },

  boolean(options: BooleanCoerceOptions = {}): BooleanColumnBuilder<false> {
    return new BooleanColumnBuilder<false>({
      kind: 'boolean',
      aliases: [],
      required: false,
      unique: false,
      coerce: options,
      refiners: [],
    });
  },

  enum<const TValues extends readonly [string, ...string[]]>(
    values: TValues,
  ): EnumColumnBuilder<TValues[number], false> {
    return new EnumColumnBuilder<TValues[number], false>({
      kind: 'enum',
      aliases: [],
      required: false,
      unique: false,
      values,
      caseInsensitive: false,
      refiners: [],
    });
  },

  custom<TValue>(parse: CustomColumnParser<TValue>): CustomColumnBuilder<TValue, false> {
    return new CustomColumnBuilder<TValue, false>({
      kind: 'custom',
      aliases: [],
      required: false,
      unique: false,
      parse,
      refiners: [],
    });
  },
};
