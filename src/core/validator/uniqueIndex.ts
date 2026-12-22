/**
 * Incremental O(1) frequency index for dataset-wide `.unique()` column checks.
 *
 * Tracks `normalizedValue -> Set<rowIndex>` alongside a reverse `rowIndex -> key`
 * table so editing a single cell in `patchCell()` immediately flags new collisions
 * and un-flags the remaining peer row when a duplicate is resolved.
 */

export interface UniqueRemoveResult {
  /**
   * When removing a row drops a duplicate group from 2 down to 1, contains the
   * sole surviving row index whose `DUPLICATE_VALUE` error can now be cleared.
   */
  clearedPeerRowIndex?: number;
}

export interface UniqueAddResult {
  /** True when the newly inserted value collides with at least one other row. */
  isDuplicate: boolean;
  /**
   * When inserting a value grows a group from 1 to 2, contains the previously
   * unique row index that must now also be flagged as a duplicate.
   */
  newlyFlaggedPeerRowIndex?: number;
}

export class ColumnUniqueIndex {
  private readonly valueToRows = new Map<string, Set<number>>();
  private readonly rowToValue = new Map<number, string>();

  /**
   * Registers a row's normalized unique key.
   */
  add(rowIndex: number, key: string): UniqueAddResult {
    this.rowToValue.set(rowIndex, key);

    let rows = this.valueToRows.get(key);
    if (!rows) {
      rows = new Set([rowIndex]);
      this.valueToRows.set(key, rows);
      return { isDuplicate: false };
    }

    const previousSize = rows.size;
    let firstPeer: number | undefined;
    if (previousSize === 1) {
      for (const existing of rows) {
        firstPeer = existing;
      }
    }

    rows.add(rowIndex);

    if (previousSize === 1 && firstPeer !== undefined && firstPeer !== rowIndex) {
      return { isDuplicate: true, newlyFlaggedPeerRowIndex: firstPeer };
    }

    return { isDuplicate: rows.size > 1 };
  }

  /**
   * Removes a row's previously registered unique key (if any).
   */
  remove(rowIndex: number): UniqueRemoveResult {
    const oldKey = this.rowToValue.get(rowIndex);
    if (oldKey === undefined) {
      return {};
    }

    this.rowToValue.delete(rowIndex);
    const rows = this.valueToRows.get(oldKey);
    if (!rows) {
      return {};
    }

    rows.delete(rowIndex);

    if (rows.size === 0) {
      this.valueToRows.delete(oldKey);
      return {};
    }

    if (rows.size === 1) {
      let survivor: number | undefined;
      for (const remaining of rows) {
        survivor = remaining;
      }
      return survivor !== undefined ? { clearedPeerRowIndex: survivor } : {};
    }

    return {};
  }

  /**
   * Returns true if the given row currently collides with another row on this column.
   */
  isRowDuplicate(rowIndex: number): boolean {
    const key = this.rowToValue.get(rowIndex);
    if (key === undefined) return false;
    const rows = this.valueToRows.get(key);
    return rows !== undefined && rows.size > 1;
  }
}
