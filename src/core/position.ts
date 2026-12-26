import { Anchor, type IAnchor } from './anchor.js';
import { MAX_COLUMNS, MAX_ROWS, parseAddress } from './address.js';
import { Range } from './range.js';
import type { Worksheet } from './worksheet.js';

/** A corner on the grid. Columns and rows count from zero, and a fraction lies inside a cell. */
export type Corner =
  | Pick<IAnchor, 'col' | 'row'>
  | Pick<IAnchor, 'nativeCol' | 'nativeRow' | 'nativeColOff' | 'nativeRowOff'>;
/** Pixels at 96 per inch. */
export interface Extent {
  width: number;
  height: number;
}
/** What an object does when the cells below it change. */
export const anchorModes = ['oneCell', 'twoCell', 'absolute'] as const;
export type AnchorMode = (typeof anchorModes)[number];

/** Where a drawing object lies. Either `br` or `ext` is set. */
export interface ObjectRange {
  readonly tl: Anchor;
  readonly br?: Anchor | undefined;
  readonly ext?: Extent | undefined;
  readonly editAs: AnchorMode;
}
interface PositionInput {
  readonly tl: Corner;
  readonly br?: Corner | undefined;
  readonly ext?: Extent | undefined;
  readonly editAs?: AnchorMode | undefined;
}

// Both corners are independently editable. Check them together at capture
// so callers can move either endpoint first without losing the other handle.
function checkBounds(what: string, tl: Anchor, br?: Anchor): void {
  if (tl.col >= MAX_COLUMNS || tl.row >= MAX_ROWS)
    throw new RangeError(`${what.replace(/^./, (c) => c.toUpperCase())} starts outside sheet`);
  // Compare the stored cell offsets. Fractions clamp to a narrow column, and
  // Excel saves pictures that are smaller than one of those.
  if (
    br &&
    ((br.nativeCol - tl.nativeCol || br.nativeColOff - tl.nativeColOff) < 0 ||
      (br.nativeRow - tl.nativeRow || br.nativeRowOff - tl.nativeRowOff) < 0)
  )
    throw new RangeError(`Invalid ${what} rectangle`);
}

export function checkedExtent({ width, height }: Extent, what: string): Extent {
  for (const size of [width, height])
    if (!Number.isFinite(size) || size < 0 || !Number.isSafeInteger(Math.round(size * 9525)))
      throw new RangeError(`Invalid ${what} dimensions`);
  return { width, height };
}

// An address names a whole cell, as in a range string: the object starts at
// its top left and ends at its bottom right. The declarations omit this form.
function corner(input: Corner, end: 0 | 1): Corner {
  const value: unknown = input;
  if (typeof value !== 'string') return input;
  const { row, col } = parseAddress(value);
  return { col: col - 1 + end, row: row - 1 + end };
}

/** The position of a picture or another object. `what` names it in errors. */
export function objectRange(
  sheet: Worksheet,
  input: string | PositionInput,
  what: string,
): ObjectRange {
  if (typeof input === 'string') {
    const { top, left, bottom, right } = Range.parseCorners(input);
    input = { tl: { col: left - 1, row: top - 1 }, br: { col: right, row: bottom } };
  }
  // As in ExcelJS, unset settings take their defaults.
  const editAs = input.editAs || 'oneCell';
  if (!anchorModes.includes(editAs)) throw new RangeError(`Invalid ${what} positioning mode`);
  // ExcelJS places a picture without a start at A1.
  const tl = new Anchor(sheet, corner(input.tl ?? { col: 0, row: 0 }, 0));
  const end = 'br' in input ? (input.br ?? undefined) : undefined;
  const ext = 'ext' in input ? input.ext : undefined;
  if (end !== undefined) {
    const br = new Anchor(sheet, corner(end, 1));
    checkBounds(what, tl, br);
    // As in ExcelJS, the corner decides the size when both are given.
    return { tl, editAs, br };
  }
  checkBounds(what, tl);
  if (ext === undefined) throw new RangeError(`Missing ${what} dimensions`);
  checkedExtent(ext, what);
  return { tl, editAs, ext };
}

/** Check a range again after its corners may have moved. */
export function captureRange({ tl, br }: ObjectRange, worksheet: Worksheet, what: string): void {
  // Native offsets are serialized onto the object's own sheet. Validate
  // both corners at that scale, even when the caller edits at another one.
  const atOwner = (anchor: Anchor) =>
    anchor.worksheet === worksheet ? anchor : new Anchor(worksheet, anchor.model);
  checkBounds(what, atOwner(tl), br && atOwner(br));
}
