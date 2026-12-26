import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import type { Range } from './range.js';

type Band = { readonly top: number; readonly bottom: number; readonly width: number };

// A removed point leaves a hole. Its row still exists, and neither array
// shrinks. Keep these lengths separately from the rectangles exported to XLSX.
// Adjacent rows of equal length take one band, even across an entire sheet.
export class MatrixShape {
  length = 0;
  #bands: Band[] = [];

  /** The position of the first band that ends at this row or below it. */
  #from(row: number): number {
    let start = 0,
      end = this.#bands.length;
    while (start < end) {
      const mid = Math.floor((start + end) / 2);
      if (this.#bands[mid]!.bottom < row) start = mid + 1;
      else end = mid;
    }
    return start;
  }

  width(row: number): number | undefined {
    const band = this.#bands[this.#from(row)];
    return band && band.top <= row ? band.width : undefined;
  }

  *rows() {
    for (const { top, bottom } of this.#bands) for (let row = top; row <= bottom; row++) yield row;
  }

  #append(top: number, bottom: number, width: number) {
    if (top > bottom || top > MAX_ROWS) return;
    bottom = Math.min(bottom, MAX_ROWS);
    const bands = this.#bands;
    const last = bands.at(-1);
    // An earlier list can share the last band.
    if (last && last.bottom + 1 === top && last.width === width)
      bands[bands.length - 1] = { ...last, bottom };
    else bands.push({ top, bottom, width });
  }

  // Replace an interval, preserving wider rows only for range additions.
  #write(top: number, bottom: number, width?: number, grow = false) {
    const all = this.#bands;
    if (top > (all.at(-1)?.bottom ?? 0)) {
      if (width !== undefined) this.#append(top, bottom, width);
      return;
    }
    // Rebuild only the bands in these rows and the two that can join them. An
    // active walk keeps the former list.
    const first = Math.max(0, this.#from(top) - 1);
    let end = first + 1;
    while (end < all.length && all[end - 1]!.top <= bottom) end++;
    const bands = all.slice(first, end);
    this.#bands = [];
    let next = top;
    const fill = (end: number) => {
      if (width !== undefined) this.#append(next, end, width);
      next = end + 1;
    };
    for (const band of bands) {
      if (band.bottom < top || band.top > bottom) {
        if (band.top > bottom && next <= bottom) fill(bottom);
        this.#append(band.top, band.bottom, band.width);
        continue;
      }
      this.#append(band.top, top - 1, band.width);
      if (grow && width !== undefined && band.width > width) {
        fill(Math.max(top, band.top) - 1);
        const end = Math.min(bottom, band.bottom);
        this.#append(next, end, band.width);
        next = end + 1;
      }
      if (band.bottom > bottom) {
        fill(bottom);
        this.#append(bottom + 1, band.bottom, band.width);
      }
    }
    if (next <= bottom) fill(bottom);
    this.#bands = all.slice(0, first).concat(this.#bands, all.slice(end));
  }

  include({ top, bottom, right }: Range) {
    this.length = Math.max(this.length, bottom + 1);
    this.#write(top, bottom, right + 1, true);
  }

  setRow(row: number, width: number | undefined) {
    if (width !== undefined) this.length = Math.max(this.length, row + 1);
    this.fillRows(row, row, width);
  }

  fillRows(top: number, bottom: number, width: number | undefined) {
    this.#write(top, bottom, width);
  }

  reverseRows(last: number) {
    if (this.width(last) !== undefined) throw new RangeError('Matrix indices start at one');
    const bands = this.#bands;
    this.#bands = [];
    for (let i = bands.length - 1; i >= 0; i--) {
      const { top, bottom, width } = bands[i]!;
      this.#append(last - bottom, last - top, width);
    }
  }

  // Read all three slices from the original bands, including for overlaps.
  // A missing band is a hole, distinct from a present row of width zero.
  copyRows(target: number, source: number, count: number) {
    const bands = this.#bands;
    this.#bands = [];
    const copy = (first: number, limit: number, delta: number) => {
      for (const { top, bottom, width } of bands) {
        if (bottom < first) continue;
        if (top >= limit) break;
        this.#append(Math.max(top, first) + delta, Math.min(bottom, limit - 1) + delta, width);
      }
    };
    copy(1, target, 0);
    copy(source, source + count, target - source);
    copy(target + count, MAX_ROWS + 1, 0);
    this.length = Math.max(this.length, (this.#bands.at(-1)?.bottom ?? -1) + 1);
  }

  resize(length: number) {
    if (length < this.length) this.#write(Math.max(1, length), MAX_ROWS);
    this.length = length;
  }

  splice(axis: 'row' | 'column', start: number, remove: number, insert: number) {
    const adjusted = (length: number, limit: number) =>
      Math.min(limit + 1, length - Math.min(remove, Math.max(0, length - start)) + insert);
    const bands = this.#bands;
    this.#bands = [];
    if (axis === 'column') {
      for (const { top, bottom, width } of bands)
        this.#append(top, bottom, adjusted(width, MAX_COLUMNS));
      return;
    }
    const at = Math.min(start, this.length);
    for (const { top, bottom, width } of bands) this.#append(top, Math.min(at - 1, bottom), width);
    this.#append(Math.max(1, at), at + insert - 1, 0);
    const shift = insert - remove;
    for (const { top, bottom, width } of bands)
      this.#append(Math.max(top, at + remove) + shift, bottom + shift, width);
    this.length = adjusted(this.length, MAX_ROWS);
  }
}
