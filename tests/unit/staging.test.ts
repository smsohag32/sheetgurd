import { describe, expect, it, vi } from 'vitest';
import { createSheetStagingStore } from '../../src/react/useSheetStaging.js';

describe('createSheetStagingStore', () => {
  it('stages, notifies subscribers, and consumes binary inputs without serialization', () => {
    const store = createSheetStagingStore();
    const listener = vi.fn();
    const unsubscribe = store.subscribe(listener);

    const payload = new Uint8Array([1, 2, 3, 4]);
    store.set('loans-upload', payload, { fileName: 'loans.xlsx', meta: { batchId: 'B-1' } });

    expect(listener).toHaveBeenCalledTimes(1);
    const peek = store.get<{ batchId: string }>('loans-upload');
    expect(peek?.fileName).toBe('loans.xlsx');
    expect(peek?.meta?.batchId).toBe('B-1');
    expect(peek?.input).toBe(payload);

    const consumed = store.consume<{ batchId: string }>('loans-upload');
    expect(consumed?.input).toBe(payload);
    expect(store.get('loans-upload')).toBeUndefined();
    expect(listener).toHaveBeenCalledTimes(2);

    unsubscribe();
    store.clear();
    expect(listener).toHaveBeenCalledTimes(2);
  });
});
