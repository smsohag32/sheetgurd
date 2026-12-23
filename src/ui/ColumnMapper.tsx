/**
 * Compact, missing-column-first header mapper (`ColumnMapper`).
 *
 * Instead of dumping every unrecognized column from a mismatched file into a
 * huge vertical list, this component focuses on the missing required schema
 * columns (1 row per missing required field) and surfaces a clear wrong-template
 * alert when header overlap is low.
 */

import { useMemo, useState } from 'react';
import type { ColumnRecord, SheetSchema } from '../core/schema/defineSheetSchema.js';
import type { HeaderDiagnostics, UnmappedHeader } from '../core/types.js';
import { SheetSelect, type SheetSelectOption } from './SheetSelect.js';
import { slotProps, type SheetGuardStylingProps } from './types.js';

export interface ColumnMapperProps<TColumns extends ColumnRecord> extends SheetGuardStylingProps {
  schema: SheetSchema<TColumns>;
  diagnostics: HeaderDiagnostics;
  onApplyMapping: (manualMapping: Record<number, string>) => void;
}

export function ColumnMapper<TColumns extends ColumnRecord>({
  schema,
  diagnostics,
  onApplyMapping,
  unstyled,
  classNames,
  styles,
}: ColumnMapperProps<TColumns>) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles };
  const [showOptional, setShowOptional] = useState(false);

  // State maps canonical `columnKey -> file colIndex` for clean 1-to-1 binding.
  const [keyToColIdx, setKeyToColIdx] = useState<Record<string, number>>(() => {
    const initial: Record<string, number> = {};
    for (const item of diagnostics.resolved) {
      initial[item.columnKey] = item.colIndex;
    }
    return initial;
  });

  // Reverse lookup of fuzzy suggestions keyed by target schema `columnKey`.
  const suggestionByKey = useMemo(() => {
    const map = new Map<string, UnmappedHeader>();
    for (const item of diagnostics.unmapped) {
      const targetKey = item.suggestion?.columnKey;
      if (!targetKey) continue;
      const existing = map.get(targetKey);
      if (!existing || item.suggestion!.distance < existing.suggestion!.distance) {
        map.set(targetKey, item);
      }
    }
    return map;
  }, [diagnostics.unmapped]);

  const missingRequiredKeys = diagnostics.missingRequired;
  const missingOptionalKeys = useMemo(
    () =>
      schema.columnKeys.filter(
        (key) =>
          !diagnostics.columnKeyToIndex.has(key) &&
          !schema.columns[key]?.config.required,
      ),
    [schema, diagnostics.columnKeyToIndex],
  );

  const totalExpected = schema.columnKeys.length;
  const matchedCount = diagnostics.resolved.length;
  const isLikelyWrongTemplate =
    diagnostics.unmapped.length > totalExpected ||
    (totalExpected > 0 && matchedCount / totalExpected < 0.5);

  const assignColumn = (columnKey: string, colIndexValue: string) => {
    setKeyToColIdx((prev) => {
      const next = { ...prev };
      if (colIndexValue === '') {
        delete next[columnKey];
      } else {
        const parsedIdx = Number(colIndexValue);
        // Prevent two schema columns from claiming the same file column.
        for (const [k, existingIdx] of Object.entries(next)) {
          if (existingIdx === parsedIdx) {
            delete next[k];
          }
        }
        next[columnKey] = parsedIdx;
      }
      return next;
    });
  };

  const handleApply = () => {
    const manualMapping: Record<number, string> = {};
    for (const [columnKey, colIdx] of Object.entries(keyToColIdx)) {
      manualMapping[colIdx] = columnKey;
    }
    onApplyMapping(manualMapping);
  };

  const unmappedOptions = useMemo<SheetSelectOption[]>(
    () => [
      { value: '', label: 'Ignore / unmapped' },
      ...diagnostics.unmapped.map((item) => ({
        value: String(item.colIndex),
        label: item.rawHeader || `Column ${item.colIndex + 1}`,
        meta: `Col #${item.colIndex + 1}`,
      })),
    ],
    [diagnostics.unmapped],
  );

  const renderMappingRow = (columnKey: string, required: boolean) => {
    const colDef = schema.columns[columnKey];
    const label = colDef?.config.label ?? columnKey;
    const selectedIdx = keyToColIdx[columnKey];
    const suggested = suggestionByKey.get(columnKey);

    return (
      <div key={columnKey} {...slotProps('mapperRow', 'sg-mapper-row', styling)}>
        <div>
          <strong style={{ fontSize: 13 }}>
            {label}
            {required && <span style={{ color: 'var(--sg-danger, #dc2626)' }}> *</span>}
          </strong>
          {suggested && selectedIdx !== suggested.colIndex && (
            <div style={{ marginTop: 3, fontSize: 12, opacity: 0.85 }}>
              Suggested: <em>{suggested.rawHeader}</em>{' '}
              <button
                type="button"
                style={{
                  background: 'none',
                  border: 'none',
                  padding: 0,
                  textDecoration: 'underline',
                  cursor: 'pointer',
                  color: 'inherit',
                  fontWeight: 600,
                }}
                onClick={() => assignColumn(columnKey, String(suggested.colIndex))}
              >
                Use
              </button>
            </div>
          )}
        </div>

        <SheetSelect
          value={selectedIdx !== undefined ? String(selectedIdx) : ''}
          onChange={(val) => assignColumn(columnKey, val)}
          options={unmappedOptions}
          placeholder="Select uploaded column..."
          ariaLabel={`Select file column for ${label}`}
          unstyled={unstyled}
        />

        <span className={!unstyled ? 'sg-mapper-tag' : undefined}>
          {required ? 'Required' : 'Optional'}
        </span>
      </div>
    );
  };

  return (
    <div {...slotProps('mapper', 'sg-mapper', styling)}>
      <div className={!unstyled ? 'sg-header' : undefined}>
        <div>
          <strong style={{ fontSize: 14 }}>
            Map Missing Columns ({missingRequiredKeys.length} required)
          </strong>
          {isLikelyWrongTemplate && (
            <p className={!unstyled ? 'sg-subtitle' : undefined}>
              This file may not match the expected <strong>{schema.title}</strong> template — only{' '}
              {matchedCount} of {totalExpected} expected columns matched (
              {diagnostics.unmapped.length} extra headers ignored).
            </p>
          )}
        </div>

        <button
          type="button"
          {...slotProps('primaryButton', 'sg-btn sg-btn-primary', styling)}
          onClick={handleApply}
        >
          Apply Mapping &amp; Re-validate
        </button>
      </div>

      {missingRequiredKeys.map((key) => renderMappingRow(key, true))}

      {missingOptionalKeys.length > 0 && diagnostics.unmapped.length > 0 && (
        <div>
          <button
            type="button"
            style={{
              background: 'none',
              border: 'none',
              padding: 0,
              fontSize: 12,
              cursor: 'pointer',
              textDecoration: 'underline',
              color: 'var(--sg-text-muted, inherit)',
            }}
            onClick={() => setShowOptional((v) => !v)}
          >
            {showOptional
              ? 'Hide optional columns'
              : `Map optional columns (${missingOptionalKeys.length} unmatched)`}
          </button>

          {showOptional && (
            <div style={{ display: 'flex', flexDirection: 'column', gap: 8, marginTop: 8 }}>
              {missingOptionalKeys.map((key) => renderMappingRow(key, false))}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
