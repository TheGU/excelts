import type { Location } from './range.js';

/** Files rectangles by row, so that finding those near a row or an area does
 * not visit all the others. Disjoint rectangles share one row of the sheet at
 * most 16,384 times, however many there are. */
export class RangeIndex<T extends Location> {
  // A band is a power of two rows, at least as high as each of its rectangles.
  // The top row alone selects the band. A rectangle can reach the next one.
  readonly #levels = new Map<number, Map<number, T[]>>();

  #place({ top, bottom }: Location): [height: number, band: number] {
    const height = 1 << (32 - Math.clz32(bottom - top));
    return [height, Math.floor(top / height)];
  }
  add(range: T): void {
    const [height, band] = this.#place(range);
    let bands = this.#levels.get(height);
    if (!bands) this.#levels.set(height, (bands = new Map()));
    const ranges = bands.get(band);
    if (ranges) ranges.push(range);
    else bands.set(band, [range]);
  }
  delete(range: T): void {
    const [height, band] = this.#place(range);
    const bands = this.#levels.get(height);
    const ranges = bands?.get(band);
    const index = ranges?.indexOf(range) ?? -1;
    if (index < 0) return;
    if (ranges!.length > 1) ranges!.splice(index, 1);
    else if (bands!.size > 1) bands!.delete(band);
    else this.#levels.delete(height);
  }
  clear(): void {
    this.#levels.clear();
  }
  /** The rectangles that share a cell with this area, by row and column. */
  find({ top, left, bottom, right }: Location): T[] {
    const found: T[] = [];
    const collect = (ranges: readonly T[] = []) => {
      for (const range of ranges)
        if (
          range.top <= bottom &&
          range.bottom >= top &&
          range.left <= right &&
          range.right >= left
        )
          found.push(range);
    };
    for (const [height, bands] of this.#levels) {
      const first = Math.floor((top - height + 1) / height);
      const last = Math.floor(bottom / height);
      if (last - first < bands.size)
        for (let band = first; band <= last; band++) collect(bands.get(band));
      else for (const ranges of bands.values()) collect(ranges);
    }
    return found.length > 1 ? found.sort((a, b) => a.top - b.top || a.left - b.left) : found;
  }
}
