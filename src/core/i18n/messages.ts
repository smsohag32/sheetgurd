/**
 * Default English error message catalog and formatter for deterministic ErrorCodes.
 *
 * Consumers can pass a partial `messages` override to `validateWorkbook` to localize
 * errors (e.g., Bangla, Arabic, Spanish) or tailor domain wording per column.
 */

import type {
  ErrorCode,
  ErrorMessageCatalog,
  ErrorMessageContext,
  ErrorMessageFormatter,
} from '../types.js';

/**
 * Built-in English message formatters covering every ErrorCode.
 */
export const DEFAULT_ERROR_MESSAGES: Readonly<Record<ErrorCode, ErrorMessageFormatter>> = {
  REQUIRED: ({ label }) => `${label} is required`,
  INVALID_STRING: ({ label }) => `${label} must be a valid text value`,
  MIN_LENGTH: ({ label, min }) => `${label} must be at least ${min} characters`,
  MAX_LENGTH: ({ label, max }) => `${label} must be at most ${max} characters`,
  PATTERN_MISMATCH: ({ label }) => `${label} does not match the expected format`,
  INVALID_NUMBER: ({ label }) => `${label} must be a valid number`,
  NOT_INTEGER: ({ label }) => `${label} must be a whole number`,
  MIN_VALUE: ({ label, min }) => `${label} must be at least ${min}`,
  MAX_VALUE: ({ label, max }) => `${label} must be at most ${max}`,
  INVALID_DATE: ({ label, formats }) =>
    formats && formats.length > 0
      ? `${label} must be a valid date (${formats.join(', ')})`
      : `${label} must be a valid date`,
  DATE_BEFORE_MIN: ({ label, min }) => `${label} must be on or after ${min}`,
  DATE_AFTER_MAX: ({ label, max }) => `${label} must be on or before ${max}`,
  INVALID_BOOLEAN: ({ label }) => `${label} must be a boolean value (true/false, yes/no, 1/0)`,
  ENUM_MISMATCH: ({ label, allowedValues }) =>
    allowedValues && allowedValues.length > 0
      ? `${label} must be one of: ${allowedValues.join(', ')}`
      : `${label} is not an allowed value`,
  DUPLICATE_VALUE: ({ label, rawValue }) =>
    `Duplicate value "${rawValue}" in ${label}; values must be unique`,
  ROW_RULE_FAILED: ({ label }) => `${label} failed cross-column validation`,
  CUSTOM_ERROR: ({ label }) => `${label} is invalid`,
};

/**
 * Resolves a human-readable error message for the given code using an optional
 * user-supplied catalog, falling back to the built-in English defaults.
 */
export function formatErrorMessage(
  code: ErrorCode,
  context: ErrorMessageContext,
  overrides?: ErrorMessageCatalog,
): string {
  const formatter = overrides?.[code] ?? DEFAULT_ERROR_MESSAGES[code];
  return typeof formatter === 'function' ? formatter(context) : formatter;
}
