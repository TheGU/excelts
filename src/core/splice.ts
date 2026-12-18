import { checkColumn, checkRow } from './address.js';
import { Range } from './range.js';

export function checkSplice(
  axis: 'row' | 'column',
  start: number,
  remove: number,
  insert: number,
): void {
  const check = axis === 'row' ? checkRow : checkColumn;
  check(start);
  if (![remove, insert].every((n) => Number.isSafeInteger(n) && n >= 0))
    throw new RangeError('Invalid splice count');
  if (remove || insert) check(start + Math.max(remove, insert) - 1);
}

/** Transform a named range through a row or column insertion/deletion. */
export function spliceRange(
  range: Range,
  axis: 'row' | 'column',
  start: number,
  remove: number,
  insert: number,
): Range[] {
  const lo = axis === 'row' ? range.top : range.left;
  const hi = axis === 'row' ? range.bottom : range.right;

  const fixedLo = axis === 'row' ? range.left : range.top;
  const fixedHi = axis === 'row' ? range.right : range.bottom;
  const end = start + remove - 1;
  const delta = insert - remove;
  const pieces: [number, number][] = [];
  const add = (a: number, b: number, shift: number) => {
    a += shift;
    b += shift;
    if (a <= b) pieces.push([a, b]);
  };
  if (lo < start) add(lo, Math.min(hi, start - 1), 0);
  if (hi > end) add(Math.max(lo, end + 1), hi, delta);
  if (!pieces.length) return [];
  if (remove > 0 && insert === 0 && pieces.length === 2 && pieces[0]![1] + 1 >= pieces[1]![0]) {
    pieces[0]![1] = pieces[1]![1];
    pieces.pop();
  }
  return pieces.map(([a, b]) =>
    axis === 'row' ? new Range(a, fixedLo, b, fixedHi) : new Range(fixedLo, a, fixedHi, b),
  );
}
