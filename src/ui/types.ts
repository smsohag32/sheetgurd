/**
 * Styling and customization contract for `sheetguard/ui`.
 *
 * Supports three composable customization layers so consumers are never locked
 * into a specific CSS framework:
 * 1. CSS custom properties (`--sg-*`) in `sheetguard/ui/styles.css`
 * 2. Per-slot `classNames` and inline `styles` overrides (works with Tailwind / CSS Modules)
 * 3. `unstyled` mode to strip default `sg-*` classes while preserving `data-slot` attributes
 */

import type { CSSProperties } from 'react';

export type SheetGuardSlot =
  | 'root'
  | 'header'
  | 'title'
  | 'subtitle'
  | 'dropzone'
  | 'dropzoneActive'
  | 'progressTrack'
  | 'progressFill'
  | 'mapper'
  | 'mapperRow'
  | 'toolbar'
  | 'searchInput'
  | 'filterGroup'
  | 'filterButton'
  | 'filterButtonActive'
  | 'tableWrap'
  | 'table'
  | 'thead'
  | 'th'
  | 'tr'
  | 'td'
  | 'errorCell'
  | 'cellInput'
  | 'pagination'
  | 'primaryButton'
  | 'secondaryButton'
  | 'dangerButton'
  | 'badge'
  | 'errorBanner'
  | 'drawer';

export type SheetGuardClassNames = Partial<Record<SheetGuardSlot, string>>;
export type SheetGuardStyles = Partial<Record<SheetGuardSlot, CSSProperties>>;

export interface SheetGuardStylingProps {
  /** Strip default `sg-*` classes so callers can style purely via `classNames` or `data-slot`. */
  unstyled?: boolean;
  /** Per-slot custom class names appended to (or replacing) default classes. */
  classNames?: SheetGuardClassNames;
  /** Per-slot inline style overrides. */
  styles?: SheetGuardStyles;
  /** Optional theme attribute (`light` or `dark`); defaults to inheriting host CSS. */
  theme?: 'light' | 'dark';
}

/**
 * Joins truthy class strings cleanly without external `clsx` dependency.
 */
export function cx(...parts: Array<string | false | null | undefined>): string | undefined {
  const joined = parts.filter(Boolean).join(' ');
  return joined.length > 0 ? joined : undefined;
}

/**
 * Resolves `className`, `style`, and `data-slot` props for a named UI slot.
 */
export function slotProps(
  slot: SheetGuardSlot,
  defaultClass: string,
  styling?: SheetGuardStylingProps,
  extraClass?: string,
): {
  'data-slot': SheetGuardSlot;
  className?: string;
  style?: CSSProperties;
} {
  return {
    'data-slot': slot,
    className: cx(!styling?.unstyled && defaultClass, extraClass, styling?.classNames?.[slot]),
    style: styling?.styles?.[slot],
  };
}
