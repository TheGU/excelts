import { parseAddress, columnLabel } from './address.js';
import { Range as Rectangle, type Location, type RangeArguments } from './range.js';
import { checkedSheetName } from './sheet-name.js';
import type { Row } from './row.js';

type Qualified = Location & { sheetName?: string | undefined };
type Input = RangeArguments | [Qualified];
const origin = new Rectangle(1, 1, 1, 1);

function point(value: string) {
  if (value.length > 80) throw new RangeError('Invalid qualified address');
  const bang = value.lastIndexOf('!');
  if (bang < 0) return { ...parseAddress(value), sheetName: undefined };
  const label = value.slice(0, bang);
  let name = label;
  if (label.startsWith("'")) {
    if (!/^'(?:[^']|'')+'$/.test(label)) throw new RangeError('Invalid quoted sheet name');
    name = label.slice(1, -1).replaceAll("''", "'");
  } else if (label.includes('!') || label.includes("'"))
    throw new RangeError('Invalid sheet qualifier');
  return { ...parseAddress(value.slice(bang + 1)), sheetName: checkedSheetName(name) };
}

function bounds(top: number, left: number, bottom: number, right: number): Rectangle {
  if (![top, left, bottom, right].every(Number.isInteger))
    throw new RangeError('Expected numeric coordinates');
  return new Rectangle(
    Math.min(top, bottom),
    Math.min(left, right),
    Math.max(top, bottom),
    Math.max(left, right),
  );
}

function decode(args: Input): { rect: Rectangle | undefined; name: string | undefined } {
  const values = Array.isArray(args[0]) ? args[0] : args;
  if (values.length > 5 || (Array.isArray(args[0]) && args.length > 1))
    throw new RangeError('Invalid range arguments');
  if (!values.length) return { rect: undefined, name: undefined };
  const [a, b, c, d, e] = values;
  if (
    typeof a === 'number' &&
    typeof b === 'number' &&
    typeof c === 'number' &&
    typeof d === 'number'
  )
    return { rect: bounds(a, b, c, d), name: e === undefined ? undefined : checkedSheetName(e) };
  if (typeof a === 'string') {
    if (values.length > 3 || a.length > 160 || (c !== undefined && typeof c !== 'string'))
      throw new RangeError('Invalid range arguments');
    const parts = values.length === 1 ? a.split(':') : [a, b];
    if (
      parts.length > 2 ||
      typeof parts[0] !== 'string' ||
      (parts.length === 2 && typeof parts[1] !== 'string')
    )
      throw new RangeError('Invalid range endpoints');
    const first = point(parts[0]);
    const last = typeof parts[1] === 'string' ? point(parts[1]) : first;
    const name = first.sheetName ?? last.sheetName ?? c;
    if (
      (first.sheetName && first.sheetName !== name) ||
      (last.sheetName && last.sheetName !== name) ||
      (c !== undefined && c !== name)
    )
      throw new RangeError('Conflicting worksheet names');
    return {
      rect: bounds(first.row, first.col, last.row, last.col),
      name: name === undefined ? undefined : checkedSheetName(name),
    };
  }
  if (a && typeof a === 'object' && 'top' in a && values.length === 1) {
    const { top, left, bottom, right, sheetName } = a as Qualified;
    return {
      rect: bounds(top, left, bottom, right),
      name: sheetName === undefined ? undefined : checkedSheetName(sheetName),
    };
  }
  throw new RangeError('Invalid range arguments');
}

/** A detached, editable extent. Stored worksheet regions use immutable rectangles. */
export class Range implements Location {
  #rect: Rectangle | undefined;
  #name: string | undefined;
  constructor(...args: Input) {
    this.decode(...args);
  }
  decode(...args: Input): void {
    if (args[0] instanceof Range && args.length === 1) {
      this.#rect = args[0].#rect;
      this.#name = args[0].#name;
      return;
    }
    const { rect, name } = decode(args);
    this.#rect = rect;
    this.#name = name;
  }
  setTLBR(...args: [string, string, string?] | [number, number, number, number, string?]): void {
    this.decode(...args);
  }
  forEachAddress(visit: (address: string, row: number, column: number) => void): void {
    const { top, left, bottom, right } = this.#extent;
    for (let col = left; col <= right; col++) {
      const label = columnLabel(col);
      for (let row = top; row <= bottom; row++) visit(label + row, row, col);
    }
  }
  get sheetName() {
    return this.#name;
  }
  set sheetName(name: string | undefined) {
    this.#name = name === undefined ? undefined : checkedSheetName(name);
  }
  get #extent() {
    return this.#rect ?? origin;
  }
  get top() {
    return this.#extent.top;
  }
  set top(value: number) {
    this.#rect = new Rectangle(value, this.left, this.bottom, this.right);
  }
  get bottom() {
    return this.#extent.bottom;
  }
  set bottom(value: number) {
    this.#rect = new Rectangle(this.top, this.left, value, this.right);
  }
  get left() {
    return this.#extent.left;
  }
  set left(value: number) {
    this.#rect = new Rectangle(this.top, value, this.bottom, this.right);
  }
  get right() {
    return this.#extent.right;
  }
  set right(value: number) {
    this.#rect = new Rectangle(this.top, this.left, this.bottom, value);
  }
  get #prefix() {
    const name = this.#name;
    if (!name) return '';
    return /^[A-Za-z0-9]+$/.test(name) ? name + '!' : "'" + name.replaceAll("'", "''") + "'!";
  }
  get tl() {
    return this.#extent.tl;
  }
  get br() {
    return this.#extent.br;
  }
  get $t$l() {
    return this.#extent.$t$l;
  }
  get $b$r() {
    return this.#extent.$b$r;
  }
  get range() {
    return this.#prefix + this.#extent.range;
  }
  get $range() {
    return this.#prefix + this.#extent.$range;
  }
  get shortRange() {
    return this.#prefix + this.#extent.shortRange;
  }
  get $shortRange() {
    return this.#prefix + this.#extent.$shortRange;
  }
  get count() {
    return this.#extent.count;
  }
  toString() {
    return this.range;
  }

  expand(top: number, left: number, bottom: number, right: number): void {
    const next = new Rectangle(top, left, bottom, right);
    this.#rect = this.#rect
      ? new Rectangle(
          Math.min(top, this.top),
          Math.min(left, this.left),
          Math.max(bottom, this.bottom),
          Math.max(right, this.right),
        )
      : next;
  }
  expandRow(row: Row): void {
    const dims = row.dimensions;
    if (dims) this.expand(row.number, dims.min, row.number, dims.max);
  }
  expandToAddress(address: string): void {
    const { row, col } = point(address);
    this.expand(row, col, row, col);
  }
  #matches(name: string | undefined) {
    return !name || !this.#name || this.#name === name;
  }
  contains(address: string): boolean;
  contains(row: number, col: number): boolean;
  contains(address: string | number, col?: number): boolean {
    if (typeof address === 'string') return this.containsEx(point(address));
    if (col === undefined) throw new TypeError('Missing column number');
    return this.#extent.contains(address, col);
  }
  containsEx(address: { row?: number; col?: number; sheetName?: string | undefined }): boolean {
    return this.#matches(address.sheetName) && this.#extent.containsEx(address);
  }
  intersects(other: Qualified): boolean {
    return this.#matches(other.sheetName) && this.#extent.intersects(other);
  }
}
