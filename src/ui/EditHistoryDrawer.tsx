/**
 * Theme-adaptive slide-over side drawer (`EditHistoryDrawer`) displaying all
 * inline cell edits in reverse chronological order with value diffs and
 * one-click individual revert.
 *
 * Automatically inherits host CSS variables (`--sg-*` / shadcn `--card`,
 * `--border`, `--foreground`, `--primary`) and closes cleanly on Escape or
 * backdrop click.
 */

import { useEffect } from 'react';
import type { CellEditEntry } from '../react/useSheetValidator.js';
import { slotProps, type SheetGuardStylingProps } from './types.js';

export interface EditHistoryDrawerProps extends SheetGuardStylingProps {
  open: boolean;
  onClose: () => void;
  entries: readonly CellEditEntry[];
  onRevertEdit?: (editId: string) => void;
  onUndoLast?: () => void;
}

const timeFmt = new Intl.DateTimeFormat(undefined, {
  hour: '2-digit',
  minute: '2-digit',
  second: '2-digit',
});

export function EditHistoryDrawer({
  open,
  onClose,
  entries,
  onRevertEdit,
  onUndoLast,
  unstyled,
  classNames,
  styles,
  theme,
}: EditHistoryDrawerProps) {
  const styling: SheetGuardStylingProps = { unstyled, classNames, styles, theme };

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const ordered = [...entries].reverse();

  return (
    <div
      className={!unstyled ? 'sg-drawer-backdrop' : undefined}
      data-sg-theme={theme}
      role="dialog"
      aria-modal="true"
      aria-label="Inline Edit History"
      onClick={onClose}
    >
      <aside
        {...slotProps('drawer', 'sg-drawer', styling)}
        onClick={(e) => e.stopPropagation()}
      >
        <div className={!unstyled ? 'sg-drawer-header' : undefined}>
          <div className={!unstyled ? 'sg-drawer-heading' : undefined}>
            <div className={!unstyled ? 'sg-drawer-title-row' : undefined}>
              <h3 className={!unstyled ? 'sg-drawer-title' : undefined}>Edit History</h3>
              <span className={!unstyled ? 'sg-history-pill-count' : undefined}>
                {entries.length}
              </span>
            </div>
            <p className={!unstyled ? 'sg-drawer-subtitle' : undefined}>
              Inline cell modifications made in this session
            </p>
          </div>
          <div className={!unstyled ? 'sg-drawer-actions' : undefined}>
            {onUndoLast && entries.length > 0 && (
              <button
                type="button"
                {...slotProps('secondaryButton', 'sg-btn sg-btn-secondary sg-btn-sm', styling)}
                onClick={onUndoLast}
              >
                Undo Last
              </button>
            )}
            <button
              type="button"
              aria-label="Close edit history"
              className={!unstyled ? 'sg-icon-btn' : undefined}
              onClick={onClose}
            >
              ✕
            </button>
          </div>
        </div>

        <div className={!unstyled ? 'sg-drawer-body' : undefined}>
          {ordered.length === 0 ? (
            <p className={!unstyled ? 'sg-drawer-empty' : undefined}>
              No inline edits have been made yet. Click any cell in the grid to edit.
            </p>
          ) : (
            ordered.map((item) => (
              <div key={item.id} className={!unstyled ? 'sg-history-item' : undefined}>
                <div className={!unstyled ? 'sg-history-meta' : undefined}>
                  <span className={!unstyled ? 'sg-history-loc' : undefined}>
                    Row {item.rowIndex + 2} · {item.columnLabel}
                  </span>
                  <span className={!unstyled ? 'sg-history-time' : undefined}>
                    {timeFmt.format(item.timestamp)}
                  </span>
                </div>

                <div className={!unstyled ? 'sg-history-diff' : undefined}>
                  <span className={!unstyled ? 'sg-history-old' : undefined}>
                    {item.previousValue || '(empty)'}
                  </span>
                  <span aria-hidden="true">→</span>
                  <span className={!unstyled ? 'sg-history-new' : undefined}>
                    {item.nextValue || '(empty)'}
                  </span>
                </div>

                {onRevertEdit && (
                  <div style={{ display: 'flex', justifyContent: 'flex-end', marginTop: 6 }}>
                    <button
                      type="button"
                      className={!unstyled ? 'sg-history-revert' : undefined}
                      onClick={() => onRevertEdit(item.id)}
                    >
                      Revert
                    </button>
                  </div>
                )}
              </div>
            ))
          )}
        </div>
      </aside>
    </div>
  );
}
