import { MAX_COLUMNS } from './address.js';
import type { Cell } from './cell.js';
import type { Location, Range } from './range.js';
import { RangeIndex } from './range-index.js';

// Only the live worksheet registry needs to invalidate active walks. Staged
// edits use maps of their own and cannot affect traversal before publication.
export class MergeMap extends Map<Range, Cell> {
  revision = 0;
  readonly #index = new RangeIndex<Range>();

  /** The merges that share a cell with this area. */
  find(area: Location): Range[] {
    return this.#index.find(area);
  }
  inRow(row: number): Range[] {
    return this.#index.find({ top: row, left: 1, bottom: row, right: MAX_COLUMNS });
  }

  override set(range: Range, anchor: Cell): this {
    if (!this.has(range)) this.#index.add(range);
    this.revision++;
    return super.set(range, anchor);
  }

  override delete(range: Range): boolean {
    if (!super.delete(range)) return false;
    this.#index.delete(range);
    this.revision++;
    return true;
  }

  override clear(): void {
    if (this.size) this.revision++;
    this.#index.clear();
    super.clear();
  }
}

type Spans = readonly { start: number; end: number }[];

// Public walks observe new positions inside the initial bounds. Keep a separate
// queue for each nested walk, without maintaining an index between walks.
export class GridMap<T> extends Map<number, T> {
  #onChange: ((key: number | 'splice') => void) | undefined;

  override set(key: number, value: T): this {
    if (this.#onChange && !this.has(key)) this.#onChange(key);
    return super.set(key, value);
  }

  // A splice edits the same collection in ExcelJS. Keep the original map
  // only while a callback is walking it. A full values replacement still
  // detaches the old map, leaving its unfinished walks alone.
  publishSplice(next: GridMap<T>): GridMap<T> {
    if (!this.#onChange) return next;
    super.clear();
    for (const [key, value] of next) super.set(key, value);
    this.#onChange('splice');
    return this;
  }

  // Spans are sorted disjoint intervals of lazy merge followers. An allocated
  // position inside a span is visited once, whether it was added before or
  // during a callback. Ordinary deleted positions are skipped.
  *positions(coverage: () => Spans, merges?: MergeMap, after = 0) {
    const sortedKeys = () => [...this.keys()].sort((a, b) => a - b);
    let keys = sortedKeys();
    let revision = merges?.revision;
    let spans = coverage();
    let spliced = false;
    const last = Math.max(keys.at(-1) ?? 0, spans.at(-1)?.end ?? 0);
    const pending: number[] = [];
    let dirty = false;
    const outer = this.#onChange;
    this.#onChange = (key) => {
      outer?.(key);
      if (key === 'splice') spliced = true;
      else if (key > after && key <= last) {
        pending.push(key);
        dirty = true;
      }
    };
    try {
      let i = 0,
        j = 0;
      while (after < last) {
        // Refresh only the part of the walk that changed. Merges can move
        // without changing the number of rectangles or allocated handles.
        if (revision !== merges?.revision) {
          revision = merges?.revision;
          spans = coverage();
          j = 0;
        }
        if (spliced) {
          keys = sortedKeys();
          i = 0;
          pending.length = 0;
          spliced = false;
          dirty = false;
        }
        if (dirty) {
          if (pending.length > 1) pending.sort((a, b) => b - a);
          dirty = false;
        }
        while (pending.length && pending.at(-1)! <= after) pending.pop();
        while (i < keys.length && keys[i]! <= after) i++;
        while (j < spans.length && spans[j]!.end <= after) j++;
        const span = spans[j];
        const follower = span ? Math.max(span.start, after + 1) : Infinity;
        after = Math.min(keys[i] ?? Infinity, pending.at(-1) ?? Infinity, follower);
        if (after > last) break;
        if (after === follower || this.has(after)) yield after;
      }
    } finally {
      this.#onChange = outer;
    }
  }
}

// Object rows and eachColumnKey visit names in JavaScript property order.
// Cache only names. Rebinding a key during a walk changes the next lookup.
export class ColumnKeys extends Map<string, number> {
  #order: readonly string[] | undefined;

  static ordered(keys: ReadonlyMap<string, number>): readonly string[] {
    if (keys instanceof ColumnKeys && keys.#order) return keys.#order;
    // fromEntries creates own data properties even for "__proto__".
    const order = Object.freeze(Object.keys(Object.fromEntries(keys)));
    if (keys instanceof ColumnKeys) keys.#order = order;
    return order;
  }

  override set(key: string, column: number): this {
    if (!this.has(key)) this.#order = undefined;
    return super.set(key, column);
  }

  override delete(key: string): boolean {
    const changed = super.delete(key);
    if (changed) this.#order = undefined;
    return changed;
  }
  override clear(): void {
    this.#order = undefined;
    super.clear();
  }
}
