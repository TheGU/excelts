import {
  axisBounds,
  checkColumn,
  checkRow,
  columnLabel,
  MAX_COLUMNS,
  MAX_ROWS,
} from './address.js';
import { Range } from './range.js';

/** Ranges given as whole rows or columns. They keep that spelling and, as in
 * Excel, edits along their full side leave them alone. */
export const wholeAxes = new WeakSet<Range>();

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

/** One edit along an axis. A local edit shifts the cells of a single row. */
export interface GridSplice {
  readonly axis: 'row' | 'column';
  readonly start: number;
  readonly remove: number;
  readonly insert: number;
  readonly onlyRow?: number | undefined;
}

type Lines = Pick<GridSplice, 'start' | 'remove' | 'insert'>;

/** The lines that an edit really adds or removes. The others replace a former line,
 * so a reference to them still has its place. */
export function netSplice(splice: GridSplice): GridSplice {
  const kept = Math.min(splice.remove, splice.insert);
  return kept
    ? {
        ...splice,
        start: splice.start + kept,
        remove: splice.remove - kept,
        insert: splice.insert - kept,
      }
    : splice;
}

/** Bounds of the lines that survive an edit, or undefined when none do. Lines
 * inserted between two survivors belong to the span. Others stay outside. */
export function spliceSpan(
  first: number,
  last: number,
  { start, remove, insert }: Lines,
): [first: number, last: number] | undefined {
  const after = start + remove;
  const delta = insert - remove;
  if (last < start) return [first, last];
  if (first >= start && last < after) return undefined;
  return [
    first < start ? first : Math.max(first, after) + delta,
    last < after ? start - 1 : last + delta,
  ];
}

/** The lines of a range after an edit, as in Excel. A range of every line keeps them
 * all, and no range passes the edge of the sheet. */
export function moveSpan(
  first: number,
  last: number,
  lines: GridSplice,
): [first: number, last: number] | undefined {
  const max = lines.axis === 'row' ? MAX_ROWS : MAX_COLUMNS;
  if (first === 1 && last === max) return [first, last];
  const span = spliceSpan(first, last, lines);
  return span && span[0] <= max ? [span[0], Math.min(span[1], max)] : undefined;
}

/** The range after an edit. An unchanged one keeps its identity. */
export function moveRange(range: Range, lines: GridSplice): Range | undefined {
  const { top, left, bottom, right } = range;
  const rows = lines.axis === 'row';
  const [first, last] = rows ? [top, bottom] : [left, right];
  const span = moveSpan(first, last, lines);
  if (!span) return undefined;
  const [lo, hi] = span;
  if (lo === first && hi === last) return range;
  const next = rows ? new Range(lo, left, hi, right) : new Range(top, lo, bottom, hi);
  if (wholeAxes.has(range)) wholeAxes.add(next);
  return next;
}

/** The same for a range that keeps its size when lines inside it change. */
export function moveBlock(range: Range, lines: GridSplice): Range | undefined {
  const { top, left, bottom, right } = range;
  const rows = lines.axis === 'row';
  const [first, last] = rows ? [top, bottom] : [left, right];
  if (!moveSpan(first, last, lines)) return undefined;
  const by = (moveSpan(first, first, lines)?.[0] ?? lines.start) - first;
  if (!by) return range;
  return rows
    ? new Range(top + by, left, bottom + by, right)
    : new Range(top, left + by, bottom, right + by);
}

/** The same as moveRange for the text of one range, such as A1:B2, 3:5 or A:C. */
export function moveArea(text: string, lines: GridSplice): string | undefined {
  const axis = axisBounds(text);
  if (!axis) {
    const range = Range.parseCorners(text);
    const next = moveRange(range, lines);
    return next === range ? text : next?.shortRange;
  }
  const { rows, start, end } = axis;
  if (rows !== (lines.axis === 'row')) return text;
  const span = moveSpan(start, end, lines);
  if (!span || (span[0] === start && span[1] === end)) return span && text;
  return span.map((line) => (rows ? line : columnLabel(line))).join(':');
}

/** Move, grow or shrink a merged or grouped rectangle. An unchanged one keeps its identity. */
export function spliceRectangle(range: Range, splice: GridSplice): Range | undefined {
  const { top, left, bottom, right } = range;
  const { axis, onlyRow } = splice;
  if (onlyRow !== undefined && (onlyRow < top || onlyRow > bottom)) return range;
  const [first, last] = axis === 'row' ? [top, bottom] : [left, right];
  const span = spliceSpan(first, last, splice);
  if (!span) return undefined;
  const [lo, hi] = span;
  if (lo === first && hi === last) return range;
  return axis === 'row' ? new Range(lo, left, hi, right) : new Range(top, lo, bottom, hi);
}

/** Transform a named range through a row or column insertion/deletion. */
export function spliceRange(
  range: Range,
  axis: 'row' | 'column',
  start: number,
  remove: number,
  insert: number,
  onlyRow?: number,
): Range[] {
  // A splice on one matrix row leaves the bands above and below untouched.
  if (onlyRow !== undefined) {
    const { top, bottom, left, right } = range;
    if (onlyRow < top || onlyRow > bottom || right < start) return [range];
    const pieces = spliceRange(
      new Range(onlyRow, left, onlyRow, right),
      'column',
      start,
      remove,
      insert,
    );
    if (top < onlyRow) pieces.unshift(new Range(top, left, onlyRow - 1, right));
    if (bottom > onlyRow) pieces.push(new Range(onlyRow + 1, left, bottom, right));
    return pieces;
  }
  const lo = axis === 'row' ? range.top : range.left;
  const hi = axis === 'row' ? range.bottom : range.right;

  const fixedLo = axis === 'row' ? range.left : range.top;
  const fixedHi = axis === 'row' ? range.right : range.bottom;
  const max = axis === 'row' ? MAX_ROWS : MAX_COLUMNS;
  const whole = wholeAxes.has(range);
  if (whole && lo === 1 && hi === max) return [range];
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
  return pieces.map(([a, b]) => {
    const next =
      axis === 'row' ? new Range(a, fixedLo, b, fixedHi) : new Range(fixedLo, a, fixedHi, b);
    if (whole) wholeAxes.add(next);
    return next;
  });
}
