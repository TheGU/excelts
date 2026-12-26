import type { Location } from './range.js';

// Rectangles of similar height, at least as many rows as this one and less than
// twice as many. A band is that many rows of the sheet and files a rectangle by
// its top row. All rectangles of one band therefore share a row, so they lie side
// by side, in column order. A rectangle can reach the next two bands.
interface Level<T> {
  readonly height: number;
  readonly bands: Map<number, T[]>;
  /** The outermost bands that were ever in use. */
  first: number;
  last: number;
}

let visited = 0;
/** How many bands and rectangles all searches have looked at. A reader charges this
 * work, because areas that overlap in rows but not in columns can repeat it. */
export function visitedRanges(): number {
  return visited;
}

/** Files disjoint rectangles by row and column, so that finding those near a row
 * or an area does not visit all the others. */
export class RangeIndex<T extends Location> {
  readonly #levels = new Map<number, Level<T>>();

  add(range: T): void {
    const height = levelHeight(range);
    const band = Math.floor(range.top / height);
    let level = this.#levels.get(height);
    if (!level)
      this.#levels.set(height, (level = { height, bands: new Map(), first: band, last: band }));
    level.first = Math.min(level.first, band);
    level.last = Math.max(level.last, band);
    const ranges = level.bands.get(band);
    if (ranges) ranges.splice(firstReaching(ranges, range.left), 0, range);
    else level.bands.set(band, [range]);
  }
  delete(range: T): void {
    const height = levelHeight(range);
    const band = Math.floor(range.top / height);
    const bands = this.#levels.get(height)?.bands;
    const ranges = bands?.get(band);
    if (!ranges) return;
    const index = firstReaching(ranges, range.left);
    if (ranges[index] !== range) return;
    if (ranges.length > 1) ranges.splice(index, 1);
    else if (bands!.size > 1) bands!.delete(band);
    else this.#levels.delete(height);
  }
  clear(): void {
    this.#levels.clear();
  }
  /** The rectangles that share a cell with this area, by row and column. */
  find({ top, left, bottom, right }: Location): T[] {
    const found: T[] = [];
    const collect = (ranges: readonly T[]) => {
      for (let i = firstReaching(ranges, left); i < ranges.length; i++) {
        const range = ranges[i]!;
        if (range.left > right) break;
        visited++;
        if (range.top <= bottom && range.bottom >= top) found.push(range);
      }
    };
    for (const { height, bands, first, last } of this.#levels.values()) {
      const from = Math.max(first, Math.floor((top - 2 * height + 2) / height));
      const to = Math.min(last, Math.floor(bottom / height));
      if (to - from < bands.size)
        for (let band = from; band <= to; band++) {
          visited++;
          const ranges = bands.get(band);
          if (ranges) collect(ranges);
        }
      else
        for (const [band, ranges] of bands) {
          visited++;
          if (band >= from && band <= to) collect(ranges);
        }
    }
    return found.length > 1 ? found.sort((a, b) => a.top - b.top || a.left - b.left) : found;
  }
}

function levelHeight({ top, bottom }: Location): number {
  return 1 << (31 - Math.clz32(bottom - top + 1));
}

/** The position of the first rectangle that ends in this column or after it. */
function firstReaching(ranges: readonly Location[], column: number): number {
  let start = 0;
  let end = ranges.length;
  // Files list most rectangles in order.
  if (end && ranges[end - 1]!.right < column) return end;
  while (start < end) {
    const middle = (start + end) >> 1;
    if (ranges[middle]!.right < column) start = middle + 1;
    else end = middle;
  }
  return start;
}
