/**
 * Interactive header-mapping panel surfaced when uploaded headers do not match
 * all required schema columns. Displays one-click Levenshtein fuzzy suggestions
 * alongside manual column dropdowns.
 */

import { useState } from 'react';
import type { ColumnRecord, SheetSchema } from '../core/schema/defineSheetSchema.js';
import type { HeaderDiagnostics } from '../core/types.js';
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

  const [draft, setDraft] = useState<Record<number, string>>(() => {
    const initial: Record<number, string> = {};
    for (const item of diagnostics.resolved) {
      initial[item.colIndex] = item.columnKey;
    }
    return initial;
  });

  const handleSelect = (colIndex: number, targetKey: string) => {
    setDraft((prev) => {
      const next = { ...prev };
      if (targetKey === '') {
        delete next[colIndex];
      } else {
        // Ensure a schema column isn't bound to two file columns simultaneously.
        for (const [idxStr, existingKey] of Object.entries(next)) {
          if (existingKey === targetKey) {
            delete next[Number(idxStr)];
          }
        }
        next[colIndex] = targetKey;
      }
      return next;
    });
  };

  return (
    <div {...slotProps('mapper', 'sg-mapper', styling)}>
      <div className={!unstyled ? 'sg-header' : undefined}>
        <div>
          <strong style={{ fontSize: 14 }}>Column Mapping Required</strong>
          {diagnostics.missingRequired.length > 0 && (
            <p className={!unstyled ? 'sg-subtitle' : undefined}>
              Missing required columns:{' '}
              {diagnostics.missingRequired
                .map((key) => schema.columns[key]?.config.label ?? key)
                .join(', ')}
            </p>
          )}
        </div>

        <button
          type="button"
          {...slotProps('primaryButton', 'sg-btn sg-btn-primary', styling)}
          onClick={() => onApplyMapping(draft)}
        >
          Apply Mapping &amp; Re-validate
        </button>
      </div>

      {diagnostics.unmapped.map((item) => {
        const selectedKey = draft[item.colIndex] ?? '';
        return (
          <div key={item.colIndex} {...slotProps('mapperRow', 'sg-mapper-row', styling)}>
            <div>
              <strong>{item.rawHeader || `(Column ${item.colIndex + 1})`}</strong>
              {item.suggestion && selectedKey !== item.suggestion.columnKey && (
                <div style={{ marginTop: 4, fontSize: 12 }}>
                  Did you mean <em>{item.suggestion.label}</em>?{' '}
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
                    onClick={() => handleSelect(item.colIndex, item.suggestion!.columnKey)}
                  >
                    Use suggestion
                  </button>
                </div>
              )}
            </div>

            <select
              className={!unstyled ? 'sg-select' : undefined}
              value={selectedKey}
              aria-label={`Map header ${item.rawHeader}`}
              onChange={(e) => handleSelect(item.colIndex, e.target.value)}
            >
              <option value="">-- Ignore column --</option>
              {schema.columnKeys.map((key) => {
                const colDef = schema.columns[key]!;
                const label = colDef.config.label ?? key;
                return (
                  <option key={key} value={key}>
                    {label}
                    {colDef.config.required ? ' *' : ''}
                  </option>
                );
              })}
            </select>

            <span style={{ fontSize: 12, opacity: 0.7 }}>Col #{item.colIndex + 1}</span>
          </div>
        );
      })}
    </div>
  );
}
