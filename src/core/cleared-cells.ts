import { MAX_COLUMNS } from './address.js';
import { Range, spanCoverage } from './range.js';
import { subtract } from './regions.js';

// Unmerging leaves addressable blank cells. Keep their positions, never
// their values or styles. A live cell at the same address takes precedence.
export class ClearedCells {
  #areas: Range[] = [];

  get empty(): boolean {
    return !this.#areas.length;
  }

  // Active rectangles can cover previously released positions. The live
  // merge takes precedence until the next unmerge, even if it has no style.
  *outside(merges: readonly Range[]) {
    for (const area of this.#areas) {
      let remaining = [area];
      for (const merge of merges) {
        if (!remaining.length) break;
        if (area.intersects(merge)) remaining = remaining.flatMap((part) => subtract(part, merge));
      }
      yield* remaining;
    }
  }

  get references(): string[] {
    return this.#areas.map((area) => area.range);
  }

  get lastRow(): number {
    let last = 0;
    for (const area of this.#areas) last = Math.max(last, area.bottom);
    return last;
  }

  width(row: number, bottom = row): number {
    let right = 0;
    for (const area of this.#areas)
      if (area.top <= bottom && row <= area.bottom) right = Math.max(right, area.right);
    return right;
  }

  contains(row: number, column: number): boolean {
    return this.#areas.some((area) => area.contains(row, column));
  }

  *columns(row: number) {
    for (const area of this.#areas)
      if (area.top <= row && row <= area.bottom)
        for (let col = area.left; col <= area.right; col++) yield col;
  }

  rowSpans() {
    return this.#areas.map(({ top, bottom }) => ({ start: top, end: bottom }));
  }

  *rows(first: number, end: number) {
    for (const span of spanCoverage(this.rowSpans()).spans) {
      const last = Math.min(end - 1, span.end);
      for (let n = Math.max(first, span.start); n <= last; n++) yield n;
    }
  }

  // Keep rectangles disjoint even when a later unmerge overlaps an old one.
  add(area: Range): void {
    this.#areas = this.#areas.flatMap((current) => subtract(current, area));
    this.#areas.push(area);
  }

  forget(row: number, column?: number): void {
    if (this.empty) return;
    const cut = new Range(row, column ?? 1, row, column ?? MAX_COLUMNS);
    this.#areas = this.#areas.flatMap((area) => subtract(area, cut));
  }

  spliceRows(start: number, remove: number, insert: number): ClearedCells {
    if (this.empty) return this;
    const result = new ClearedCells();
    const delta = insert - remove;
    const after = start + remove;
    for (const area of this.#areas) {
      const { top, left, bottom, right } = area;
      if (bottom < start) {
        result.add(area);
        continue;
      }
      if (top < start) result.add(new Range(top, left, start - 1, right));
      if (bottom >= after) {
        // Moving a row copies formats through its last cell, including gaps.
        result.add(
          new Range(Math.max(top, after) + delta, delta ? 1 : left, bottom + delta, right),
        );
      }
    }
    return result;
  }

  spliceColumns(start: number, remove: number, insert: number, onlyRow?: number): ClearedCells {
    if (this.empty) return this;
    const result = new ClearedCells();
    const delta = insert - remove;
    const after = start + remove;
    for (const area of this.#areas) {
      let { top, bottom } = area;
      const { left, right } = area;
      if (onlyRow !== undefined) {
        if (onlyRow < top || onlyRow > bottom) {
          result.add(area);
          continue;
        }
        if (top < onlyRow) result.add(new Range(top, left, onlyRow - 1, right));
        if (bottom > onlyRow) result.add(new Range(onlyRow + 1, left, bottom, right));
        top = bottom = onlyRow;
      }
      // A shrinking splice clears each vacated position in place.
      if (delta < 0) result.add(new Range(top, left, bottom, right));
      else if (left < start) result.add(new Range(top, left, bottom, Math.min(right, start - 1)));
      if (insert) result.add(new Range(top, start, bottom, start + insert - 1));
      const moved = Math.max(left, after) + delta;
      if (right >= after && moved <= MAX_COLUMNS)
        result.add(new Range(top, moved, bottom, Math.min(right + delta, MAX_COLUMNS)));
    }
    return result;
  }
}
