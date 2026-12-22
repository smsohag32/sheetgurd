/**
 * Zero-serialization external store for passing large `File` / `Blob` objects
 * across routes or tabs without stuffing binary payloads into Redux or URL state.
 *
 * Backed by React 18/19 `useSyncExternalStore` with an SSR-safe server snapshot
 * so Next.js App Router pages never hit hydration mismatches.
 */

import { useCallback, useSyncExternalStore } from 'react';
import type { WorkbookInput } from '../core/types.js';

export interface StagedSheetEntry<TMeta = Record<string, unknown>> {
  input: WorkbookInput;
  fileName?: string;
  stagedAt: number;
  meta?: TMeta;
}

type Listener = () => void;

export interface SheetStagingStore {
  get<TMeta = Record<string, unknown>>(key: string): StagedSheetEntry<TMeta> | undefined;
  set<TMeta = Record<string, unknown>>(
    key: string,
    input: WorkbookInput,
    options?: { fileName?: string; meta?: TMeta },
  ): void;
  consume<TMeta = Record<string, unknown>>(key: string): StagedSheetEntry<TMeta> | undefined;
  clear(key?: string): void;
  subscribe(listener: Listener): () => void;
}

/**
 * Creates an isolated in-memory staging store. Most apps can use the shared
 * `sheetStagingStore` singleton directly; tests and micro-frontends can
 * instantiate scoped stores to avoid global state leakage.
 */
export function createSheetStagingStore(): SheetStagingStore {
  const entries = new Map<string, StagedSheetEntry<unknown>>();
  const listeners = new Set<Listener>();

  const emit = () => {
    for (const listener of listeners) {
      listener();
    }
  };

  return {
    get<TMeta = Record<string, unknown>>(key: string) {
      return entries.get(key) as StagedSheetEntry<TMeta> | undefined;
    },

    set<TMeta = Record<string, unknown>>(
      key: string,
      input: WorkbookInput,
      options?: { fileName?: string; meta?: TMeta },
    ) {
      const fileName =
        options?.fileName ?? (typeof File !== 'undefined' && input instanceof File ? input.name : undefined);
      entries.set(key, {
        input,
        fileName,
        stagedAt: Date.now(),
        meta: options?.meta,
      });
      emit();
    },

    consume<TMeta = Record<string, unknown>>(key: string) {
      const entry = entries.get(key) as StagedSheetEntry<TMeta> | undefined;
      if (entry !== undefined) {
        entries.delete(key);
        emit();
      }
      return entry;
    },

    clear(key?: string) {
      if (key === undefined) {
        if (entries.size === 0) return;
        entries.clear();
        emit();
        return;
      }
      if (entries.delete(key)) {
        emit();
      }
    },

    subscribe(listener: Listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
  };
}

/** Default process-wide staging store shared across routes. */
export const sheetStagingStore = createSheetStagingStore();

const getServerSnapshot = () => undefined;

/**
 * React hook subscribed to a keyed slot in `sheetStagingStore`.
 */
export function useSheetStaging<TMeta = Record<string, unknown>>(
  key: string,
  store: SheetStagingStore = sheetStagingStore,
) {
  const entry = useSyncExternalStore(
    store.subscribe,
    () => store.get<TMeta>(key),
    getServerSnapshot,
  );

  const stage = useCallback(
    (input: WorkbookInput, options?: { fileName?: string; meta?: TMeta }) => {
      store.set(key, input, options);
    },
    [key, store],
  );

  const consume = useCallback(() => store.consume<TMeta>(key), [key, store]);
  const clear = useCallback(() => store.clear(key), [key, store]);

  return {
    entry,
    stage,
    consume,
    clear,
  };
}
