import type { Cell } from './cell.js';
import type { Range } from './range.js';
import type { Row } from './row.js';
import { spliceRectangle, type GridSplice } from './splice.js';

/** How a sheet stages the cells of one edit before publishing any of them. */
interface StagedCells {
  /** The copy of a cell beyond the edit. */
  moved(cell: Cell): Cell;
  /** A copy of a removed master at the first remaining position of its merge. */
  relocated(master: Cell, row: number, col: number): Cell;
  /** Install that copy instead of a follower. */
  place(cell: Cell): void;
}

/** Content that leaves a deleted master for the rest of its merge. */
interface MovedMaster {
  readonly range: Range;
  readonly next: Range;
  readonly from: Cell;
  readonly to: Cell;
}

/** Move, grow and shrink the merged rectangles of a sheet through one edit.
 *
 * Lines keep their order, so disjoint rectangles stay disjoint. If the master
 * is deleted, its content moves to the new top left cell. A merge that shrinks
 * to one cell ends, and the cell keeps the content. */
export class MergeEdits {
  readonly #splice: GridSplice;
  readonly #merges: ReadonlyMap<Range, Cell>;
  readonly #next = new Map<Range, Range | undefined>();
  readonly #deferred: (() => void)[] = [];
  readonly #masters: MovedMaster[] = [];
  /** At least one rectangle changes. */
  readonly changed: boolean = false;
  /** At least one rectangle disappears. */
  readonly removed: boolean = false;

  constructor(merges: ReadonlyMap<Range, Cell>, splice: GridSplice) {
    this.#merges = merges;
    this.#splice = splice;
    const { start, remove, insert, onlyRow } = splice;
    const end = remove === insert ? start + remove - 1 : Infinity;
    for (const range of merges.keys()) {
      // Cells can shift within one row only if the merge has no other row.
      if (
        onlyRow !== undefined &&
        range.top !== range.bottom &&
        range.top <= onlyRow &&
        range.bottom >= onlyRow &&
        range.right >= start &&
        range.left <= end
      )
        throw new Error('Unmerge cells before moving a merged range');
      const next = spliceRectangle(range, splice);
      if (next !== range) this.changed = true;
      if (!next) this.removed = true;
      this.#next.set(range, next);
    }
  }

  /** The merges that lose their first cell but not all others. */
  *displaced(): Iterable<{ from: { row: number; col: number }; next: Range }> {
    const { axis, start, remove } = this.#splice;
    for (const [{ top: row, left: col }, next] of this.#next) {
      const line = axis === 'row' ? row : col;
      if (next && line >= start && line < start + remove) yield { from: { row, col }, next };
    }
  }

  /** The rectangles that grow around inserted lines or keep replaced ones. */
  covering(): Range[] {
    const { axis, start, remove, insert, onlyRow } = this.#splice;
    const result: Range[] = [];
    if (!insert) return result;
    for (const [range, next] of this.#next) {
      if (!next || (onlyRow !== undefined && range.top !== onlyRow)) continue;
      const [first, last] = axis === 'row' ? [range.top, range.bottom] : [range.left, range.right];
      if (first < start && last >= start + remove) result.push(next);
    }
    return result;
  }

  /** Index the changed rectangles by stored row. A tall merge can span many
   * rows without a handle, so never expand its height. */
  areas(rows: Iterable<number>): Map<number, Range[]> {
    const result = new Map<number, Range[]>();
    const changed = [...this.#next].flatMap(([range, next]) =>
      next && next !== range ? [next] : [],
    );
    const covering = this.covering();
    const all = covering.length ? [...new Set([...changed, ...covering])] : changed;
    if (!all.length) return result;
    const ordered = [...rows].sort((a, b) => a - b);
    for (const range of all) {
      let low = 0;
      let high = ordered.length;
      while (low < high) {
        const mid = (low + high) >> 1;
        if (ordered[mid]! < range.top) low = mid + 1;
        else high = mid;
      }
      for (; low < ordered.length && ordered[low]! <= range.bottom; low++) {
        const row = ordered[low]!;
        const list = result.get(row);
        if (list) list.push(range);
        else result.set(row, [range]);
      }
    }
    return result;
  }

  /** Link the staged cells to the next rectangles. Cells that stay live are
   * linked on publication. */
  stage(staged: Map<Range, Cell>, rows: Iterable<Row>, cells: StagedCells): void {
    const { axis, start, remove, insert, onlyRow } = this.#splice;
    const after = start + remove;
    const delta = insert - remove;
    const masters = new Map<Cell, Cell>();
    for (const [range, anchor] of this.#merges) {
      const next = this.#next.get(range);
      if (!next) continue;
      const elsewhere = onlyRow !== undefined && range.top !== onlyRow;
      const line = axis === 'row' ? range.top : range.left;
      let master = anchor;
      if (!elsewhere && line >= after) {
        if (delta) master = cells.moved(anchor);
      } else if (!elsewhere && line >= start) {
        master = cells.relocated(anchor, next.top, next.left);
        cells.place(master);
        this.#masters.push({ range, next, from: anchor, to: master });
      }
      const kept = master === anchor;
      if (!kept) masters.set(anchor, master);
      if (next.count === 1 && range.count > 1) {
        // Staged copies have no link yet.
        if (kept) this.#deferred.push(() => anchor.setAnchor(undefined));
        continue;
      }
      if (!kept) master.relocateMerge(anchor, master);
      staged.set(next, master);
    }
    // Unallocated followers resolve against the new rectangle on demand.
    if (!delta && !masters.size) return;
    for (const row of rows) {
      if (axis === 'row' ? row.number < after : onlyRow !== undefined && row.number !== onlyRow)
        continue;
      for (const cell of row.storedCells()) {
        if (axis === 'column' && cell.col < after) continue;
        const former = cell.master;
        if (former === cell) continue;
        const master = masters.get(former) ?? former;
        if (delta) {
          const copy = cells.moved(cell);
          if (copy !== master) copy.relocateMerge(cell, master);
        } else if (master !== former) this.#deferred.push(() => cell.relocateMerge(cell, master));
      }
    }
  }

  /** Update the cells that stay in place, after the whole edit is valid. */
  publish(): readonly MovedMaster[] {
    for (const apply of this.#deferred) apply();
    return this.#masters;
  }
}
