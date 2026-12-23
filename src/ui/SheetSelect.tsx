/**
 * Accessible, zero-dependency searchable custom select dropdown (`SheetSelect`).
 *
 * Replaces dated native `<select>` elements across `ColumnMapper`, `SheetGrid`
 * enum cell editors, and pagination controls with a crisp popover menu that
 * supports keyboard navigation (ArrowUp/ArrowDown/Enter/Escape), live search
 * filtering, right-aligned metadata badges, and automatic host theme inheritance.
 */

import { useEffect, useMemo, useRef, useState } from 'react';
import { cx, type SheetGuardStylingProps } from './types.js';

export interface SheetSelectOption {
  value: string;
  label: string;
  /** Optional secondary right-aligned badge/meta (e.g. `Col #16`). */
  meta?: string;
}

export interface SheetSelectProps extends SheetGuardStylingProps {
  value: string;
  onChange: (value: string) => void;
  options: readonly SheetSelectOption[];
  placeholder?: string;
  emptyText?: string;
  searchable?: boolean;
  ariaLabel?: string;
  disabled?: boolean;
  compact?: boolean;
}

export function SheetSelect({
  value,
  onChange,
  options,
  placeholder = 'Select an option...',
  emptyText = 'No matching options',
  searchable,
  ariaLabel,
  disabled = false,
  compact = false,
  unstyled,
}: SheetSelectProps) {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const [highlightIndex, setHighlightIndex] = useState(0);

  const rootRef = useRef<HTMLDivElement | null>(null);
  const searchRef = useRef<HTMLInputElement | null>(null);

  const showSearch = searchable ?? options.length > 6;

  const selectedOption = useMemo(
    () => options.find((opt) => opt.value === value),
    [options, value],
  );

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return options;
    return options.filter(
      (opt) =>
        opt.label.toLowerCase().includes(q) ||
        opt.value.toLowerCase().includes(q) ||
        (opt.meta && opt.meta.toLowerCase().includes(q)),
    );
  }, [options, query]);

  useEffect(() => {
    if (!open) return;
    setHighlightIndex(0);
    if (showSearch) {
      requestAnimationFrame(() => searchRef.current?.focus());
    }

    const onMouseDown = (e: MouseEvent) => {
      if (rootRef.current && !rootRef.current.contains(e.target as Node)) {
        setOpen(false);
        setQuery('');
      }
    };
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setOpen(false);
        setQuery('');
      }
    };
    document.addEventListener('mousedown', onMouseDown);
    document.addEventListener('keydown', onKeyDown);
    return () => {
      document.removeEventListener('mousedown', onMouseDown);
      document.removeEventListener('keydown', onKeyDown);
    };
  }, [open, showSearch]);

  const commit = (nextValue: string) => {
    onChange(nextValue);
    setOpen(false);
    setQuery('');
  };

  return (
    <div ref={rootRef} className={!unstyled ? 'sg-select-root' : undefined}>
      <button
        type="button"
        disabled={disabled}
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-label={ariaLabel}
        className={
          !unstyled
            ? cx(
                'sg-select-trigger',
                compact && 'sg-select-trigger-compact',
                open && 'sg-select-trigger-open',
                !selectedOption && 'sg-select-placeholder',
              )
            : undefined
        }
        onClick={() => !disabled && setOpen((v) => !v)}
        onKeyDown={(e) => {
          if (disabled) return;
          if (e.key === 'ArrowDown' || e.key === 'Enter' || e.key === ' ') {
            if (!open) {
              e.preventDefault();
              setOpen(true);
            }
          }
        }}
      >
        <span className={!unstyled ? 'sg-select-value' : undefined}>
          {selectedOption ? selectedOption.label : placeholder}
        </span>
        <span className={!unstyled ? 'sg-select-chevron' : undefined} aria-hidden="true">
          ▾
        </span>
      </button>

      {open && (
        <div
          role="listbox"
          className={!unstyled ? 'sg-select-popover' : undefined}
          onKeyDown={(e) => {
            if (e.key === 'ArrowDown') {
              e.preventDefault();
              setHighlightIndex((i) => Math.min(filtered.length - 1, i + 1));
            } else if (e.key === 'ArrowUp') {
              e.preventDefault();
              setHighlightIndex((i) => Math.max(0, i - 1));
            } else if (e.key === 'Enter' && filtered[highlightIndex]) {
              e.preventDefault();
              commit(filtered[highlightIndex]!.value);
            }
          }}
        >
          {showSearch && (
            <div className={!unstyled ? 'sg-select-search-wrap' : undefined}>
              <input
                ref={searchRef}
                type="text"
                value={query}
                placeholder="Search options..."
                className={!unstyled ? 'sg-select-search' : undefined}
                onChange={(e) => {
                  setQuery(e.target.value);
                  setHighlightIndex(0);
                }}
              />
            </div>
          )}

          <div className={!unstyled ? 'sg-select-list' : undefined}>
            {filtered.length === 0 ? (
              <div className={!unstyled ? 'sg-select-empty' : undefined}>{emptyText}</div>
            ) : (
              filtered.map((opt, idx) => {
                const isSelected = opt.value === value;
                const isHighlighted = idx === highlightIndex;
                return (
                  <button
                    key={`${opt.value}-${idx}`}
                    type="button"
                    role="option"
                    aria-selected={isSelected}
                    className={
                      !unstyled
                        ? cx(
                            'sg-select-option',
                            isSelected && 'sg-select-option-selected',
                            isHighlighted && 'sg-select-option-active',
                          )
                        : undefined
                    }
                    onMouseEnter={() => setHighlightIndex(idx)}
                    onClick={() => commit(opt.value)}
                  >
                    <span className={!unstyled ? 'sg-select-option-label' : undefined}>
                      <span className={!unstyled ? 'sg-select-check' : undefined} aria-hidden="true">
                        {isSelected ? '✓' : ''}
                      </span>
                      <span>{opt.label}</span>
                    </span>
                    {opt.meta && (
                      <span className={!unstyled ? 'sg-select-option-meta' : undefined}>
                        {opt.meta}
                      </span>
                    )}
                  </button>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
}
