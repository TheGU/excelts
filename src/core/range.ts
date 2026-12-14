import { checkColumn, checkRow, columnLabel, parseAddress } from './address.js';

/** An immutable rectangular range of worksheet cells. */
export class Range {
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

  get range(): string {
    return `${columnLabel(this.left)}${this.top}:${columnLabel(this.right)}${this.bottom}`;
  }

  static parse(input: string): Range {
    const parts = input.split(':');
    if (parts.length < 1 || parts.length > 2) throw new RangeError('Invalid range address');
    const first = parseAddress(parts[0]!);
    const last = parseAddress(parts[1] ?? parts[0]!);
    return new Range(first.row, first.col, last.row, last.col);
  }

  contains(row: number, col: number): boolean {
    checkRow(row);
    checkColumn(col);
    return row >= this.top && row <= this.bottom && col >= this.left && col <= this.right;
  }

  intersects(other: Range): boolean {
    return (
      this.top <= other.bottom &&
      this.bottom >= other.top &&
      this.left <= other.right &&
      this.right >= other.left
    );
  }
}
