import { checkColumn, checkRow, columnLabel, parseAddress } from './address.js';

export interface Location {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** An immutable rectangular range of worksheet cells. */
export class Range implements Location {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;

  constructor(top: number, left: number, bottom: number, right: number) {
    checkRow(top);
    checkColumn(left);
    checkRow(bottom);
    checkColumn(right);
    if (bottom < top || right < left) throw new RangeError('Range bounds must be ordered');
    this.top = top;
    this.left = left;
    this.bottom = bottom;
    this.right = right;
    Object.freeze(this);
  }

  offset(rows: number, columns: number): Range {
    return new Range(
      this.top + rows,
      this.left + columns,
      this.bottom + rows,
      this.right + columns,
    );
  }

  get range(): string {
    return `${columnLabel(this.left)}${this.top}:${columnLabel(this.right)}${this.bottom}`;
  }

  get tl(): string {
    return `${columnLabel(this.left)}${this.top}`;
  }
  get br(): string {
    return `${columnLabel(this.right)}${this.bottom}`;
  }
  get $t$l(): string {
    return `$${columnLabel(this.left)}$${this.top}`;
  }
  get $b$r(): string {
    return `$${columnLabel(this.right)}$${this.bottom}`;
  }
  get $range(): string {
    return `${this.$t$l}:${this.$b$r}`;
  }
  get shortRange(): string {
    return this.count > 1 ? this.range : this.tl;
  }
  get $shortRange(): string {
    return this.count > 1 ? this.$range : this.$t$l;
  }
  get count(): number {
    return (1 + this.bottom - this.top) * (1 + this.right - this.left);
  }
  toString(): string {
    return this.range;
  }

  static fromCorners(top: number, left: number, bottom: number, right: number): Range {
    if (![top, left, bottom, right].every(Number.isInteger))
      throw new RangeError('Expected numeric coordinates');
    return new Range(
      Math.min(top, bottom),
      Math.min(left, right),
      Math.max(top, bottom),
      Math.max(left, right),
    );
  }

  static parse(input: string): Range {
    return Range.#parseLocal(input, false);
  }

  // Opt in only for references that allow the two corners in either order.
  static parseCorners(input: string): Range {
    return Range.#parseLocal(input, true);
  }

  static #parseLocal(input: string, normalize: boolean): Range {
    const parts = input.split(':');
    if (parts.length < 1 || parts.length > 2) throw new RangeError('Invalid range address');
    const first = parseAddress(parts[0]!);
    const last = parseAddress(parts[1] ?? parts[0]!);
    return normalize
      ? Range.fromCorners(first.row, first.col, last.row, last.col)
      : new Range(first.row, first.col, last.row, last.col);
  }

  contains(address: string): boolean;
  contains(row: number, col: number): boolean;
  contains(row: number | string, col?: number): boolean {
    if (typeof row === 'string') return this.containsEx(parseAddress(row));
    if (col === undefined) throw new TypeError('Missing column number');
    checkRow(row);
    checkColumn(col);
    return row >= this.top && row <= this.bottom && col >= this.left && col <= this.right;
  }

  containsEx(address: { row?: number; col?: number; sheetName?: string | undefined }): boolean {
    if (address.row === undefined || address.col === undefined) return false;
    return (
      address.row >= this.top &&
      address.row <= this.bottom &&
      address.col >= this.left &&
      address.col <= this.right
    );
  }

  intersects(other: Location): boolean {
    return (
      this.top <= other.bottom &&
      this.bottom >= other.top &&
      this.left <= other.right &&
      this.right >= other.left
    );
  }
}

// A master may be blank. All other positions in its rectangle are merged cells.
export function firstFollower(range: Location, axis: 'row' | 'column'): number {
  return axis === 'row'
    ? range.top + Number(range.left === range.right)
    : range.left + Number(range.top === range.bottom);
}

// Project disjoint rectangles onto one axis. Their projections can overlap.
export function followerCoverage(merges: Iterable<Range>, axis: 'row' | 'column') {
  const spans: { start: number; end: number }[] = [];
  for (const range of merges) {
    if (range.count > 1)
      spans.push({
        start: firstFollower(range, axis),
        end: axis === 'row' ? range.bottom : range.right,
      });
  }
  return spanCoverage(spans);
}

// Sort and coalesce a fresh projection without changing the source ranges.
export function spanCoverage(spans: { start: number; end: number }[]) {
  spans.sort((a, b) => a.start - b.start);
  const union: typeof spans = [];
  let count = 0;
  for (const span of spans) {
    const last = union.at(-1);
    if (last && span.start <= last.end + 1) {
      if (span.end > last.end) {
        count += span.end - last.end;
        last.end = span.end;
      }
    } else {
      count += span.end - span.start + 1;
      union.push(span);
    }
  }
  function contains(index: number) {
    let low = 0,
      high = union.length;
    while (low < high) {
      const mid = Math.floor((low + high) / 2);
      const span = union[mid]!;
      if (index < span.start) high = mid;
      else if (index > span.end) low = mid + 1;
      else return true;
    }
    return false;
  }
  return { count, contains, spans: union };
}

type Corners = [topLeft: string, bottomRight: string, sheetName?: string];
/** A position, or its canonical decimal text. */
type Index = number | string;
type Bounds = [top: Index, left: Index, bottom: Index, right: Index, sheetName?: string];
export type RangeArguments =
  [] | [string | Location | Readonly<Corners> | Readonly<Bounds>] | Corners | Bounds;
