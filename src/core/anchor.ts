import { Worksheet } from './worksheet.js';
import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { looseNumber } from './loose.js';

export interface IAnchor {
  col: number;
  row: number;
  nativeCol: number;
  nativeRow: number;
  nativeColOff: number;
  nativeRowOff: number;
}

type ScaleColumn = {
  readonly isCustomWidth: boolean;
  width?: number | undefined;
  hidden?: boolean | undefined;
};
type ScaleRow = { height?: number | undefined; hidden?: boolean | undefined };

/** Common worksheet dimensions used for fractional edits across library copies. */
export interface AnchorWorksheet {
  readonly id: number;
  readonly name: string;
  readonly columns: readonly Partial<ScaleColumn>[] | null;
  readonly properties?: {
    defaultColWidth?: number | undefined;
    defaultRowHeight?: number | undefined;
  };
  getColumn(index: number | string): ScaleColumn;
  getRow(index: number): ScaleRow;
  findRow(index: number): ScaleRow | undefined;
}

// Any object with worksheet dimensions can scale an anchor, including a partial
// stand-in without identity or sparse row lookup.
function isScale(value: object): value is AnchorWorksheet {
  const sheet = value as Partial<AnchorWorksheet>;
  return typeof sheet.getColumn === 'function' && typeof sheet.getRow === 'function';
}

function checkScale(sheet: AnchorWorksheet): void {
  if (sheet instanceof Worksheet) return;
  if (
    !sheet ||
    typeof sheet !== 'object' ||
    !isScale(sheet) ||
    (sheet.findRow !== undefined && typeof sheet.findRow !== 'function') ||
    (sheet.columns != null && !Array.isArray(sheet.columns))
  )
    throw new TypeError('Expected an anchor worksheet');
}

function checkedSize(size: number | undefined): number {
  if (size === undefined || !Number.isFinite(size) || size <= 0)
    throw new RangeError('Invalid anchor worksheet dimension');
  return size;
}

// Drawing offsets are EMU. Excel shows a stored column width as whole pixels of
// the widest digit of the default Calibri 11 font, which is 7 pixels wide.
const pixel = 9525;
const point = 12700;
// A column too narrow to show still keeps two corners apart.
const columnSize = (width: number) =>
  width && Math.max(1, Math.trunc(((256 * width + 18) / 256) * 7)) * pixel;
const unsizedColumn = 64 * pixel;

// The width the file states. A hidden column keeps it, as Excel does, so a
// picture stands in the same place once the column is shown again.
function colWidth(sheet: AnchorWorksheet | undefined, col: number): number {
  if (sheet instanceof Worksheet) {
    // Access existing columns only, so a lookup never defines one.
    const column = sheet.existingColumn(col + 1);
    const fallback = looseNumber(sheet.properties.defaultColWidth) || undefined;
    const width = column?.storedWidth(fallback) ?? fallback;
    return width === undefined ? unsizedColumn : columnSize(width);
  }
  const column = sheet?.columns?.[col];
  const width = column?.isCustomWidth
    ? checkedSize(column.width)
    : sheet?.properties?.defaultColWidth;
  return width === undefined ? unsizedColumn : columnSize(checkedSize(width));
}
// Prefer the sparse lookups, which do not create the row. A streaming sheet no
// longer holds committed rows, only their sizes.
function findSize(sheet: AnchorWorksheet, row: number) {
  if (sheet instanceof Worksheet) return sheet.rowSize(row + 1);
  return sheet.findRow ? sheet.findRow(row + 1) : sheet.getRow(row + 1);
}
function rowHeight(sheet: AnchorWorksheet | undefined, row: number): number {
  const own = sheet && findSize(sheet, row)?.height;
  const height =
    own === undefined ? looseNumber(sheet?.properties?.defaultRowHeight) || 15 : checkedSize(own);
  return Math.max(1, Math.round(height * point));
}

type FractionalPosition = Pick<IAnchor, 'col' | 'row'>;
export type NativePosition = Pick<
  IAnchor,
  'nativeCol' | 'nativeRow' | 'nativeColOff' | 'nativeRowOff'
>;

function standalonePosition(input: object = {}): NativePosition | FractionalPosition {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    throw new TypeError('Expected an anchor model');
  const position: Partial<IAnchor> = input;
  if (position.nativeCol !== undefined && position.nativeRow !== undefined) {
    const { nativeCol, nativeRow, nativeColOff = 0, nativeRowOff = 0 } = position;
    return { nativeCol, nativeRow, nativeColOff, nativeRowOff };
  }
  if (position.col !== undefined && position.row !== undefined)
    return { col: position.col, row: position.row };
  if (Object.getPrototypeOf(input) === Object.prototype && Object.keys(input).length === 0)
    return { col: 0, row: 0 };
  throw new RangeError('Expected both column and row coordinates');
}

function checkedPosition(position: NativePosition): NativePosition {
  const { nativeCol, nativeRow } = position;
  // ExcelJS reads a missing offset as the edge of the cell.
  const nativeColOff = position.nativeColOff ?? 0;
  const nativeRowOff = position.nativeRowOff ?? 0;
  for (const n of [nativeCol, nativeRow, nativeColOff, nativeRowOff])
    if (!Number.isSafeInteger(n) || n < 0) throw new RangeError('Invalid native anchor position');
  if (nativeCol > MAX_COLUMNS || nativeRow > MAX_ROWS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  if ((nativeRow === MAX_ROWS && nativeRowOff) || (nativeCol === MAX_COLUMNS && nativeColOff))
    throw new RangeError('Invalid anchor endpoint');
  return { nativeCol, nativeRow, nativeColOff, nativeRowOff };
}

// Stay inside the cell. The tolerance keeps a position that was read and set
// again from losing a unit to floating point.
const offset = (fraction: number, size: number) =>
  size && Math.min(size - 1, Math.floor(fraction * size + 0.001));

function columnPosition(sheet: AnchorWorksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_COLUMNS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeCol = Math.floor(value);
  return { nativeCol, nativeColOff: offset(value - nativeCol, colWidth(sheet, nativeCol)) };
}

function rowPosition(sheet: AnchorWorksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_ROWS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeRow = Math.floor(value);
  return { nativeRow, nativeRowOff: offset(value - nativeRow, rowHeight(sheet, nativeRow)) };
}

// Step over whole cells until the offset falls inside one, or the sheet ends.
// Hidden cells take no space, so an offset within a hidden first cell is unused.
function walk(
  index: number,
  offset: number,
  length: number,
  limit: number,
  size: (index: number) => number,
) {
  let extent = size(index);
  offset = (extent && offset) + length;
  while (offset >= extent && index < limit - 1) {
    offset -= extent;
    extent = size(++index);
  }
  return [index, Math.min(offset, extent)] as const;
}

const hiddenColumn = (sheet: AnchorWorksheet, col: number) =>
  sheet instanceof Worksheet ? sheet.existingColumn(col + 1)?.hidden : sheet.columns?.[col]?.hidden;
// The space a column or row takes on screen.
const shownWidth = (sheet: AnchorWorksheet, col: number) =>
  hiddenColumn(sheet, col) ? 0 : colWidth(sheet, col);
const shownHeight = (sheet: AnchorWorksheet, row: number) =>
  findSize(sheet, row)?.hidden ? 0 : rowHeight(sheet, row);

/** @internal The far corner of a picture of this size in EMU. */
export function farCorner(
  sheet: AnchorWorksheet,
  from: NativePosition,
  width: number,
  height: number,
): NativePosition {
  const [nativeCol, nativeColOff] = walk(
    from.nativeCol,
    from.nativeColOff,
    width,
    MAX_COLUMNS,
    (col) => shownWidth(sheet, col),
  );
  const [nativeRow, nativeRowOff] = walk(
    from.nativeRow,
    from.nativeRowOff,
    height,
    MAX_ROWS,
    (row) => shownHeight(sheet, row),
  );
  return { nativeCol, nativeColOff, nativeRow, nativeRowOff };
}

// Running distances along one side of the grid, extended only as far as asked.
function axis(size: (index: number) => number, limit: number) {
  const starts = [0];
  const extend = () => starts.push(starts[starts.length - 1]! + size(starts.length - 1));
  const start = (index: number) => {
    while (starts.length <= index) extend();
    return starts[index]!;
  };
  return {
    start,
    // The last corner of the grid has no cell after it.
    point: (index: number, offset: number) =>
      start(index) + (offset && Math.min(offset, size(index))),
    // The last cell that starts at or before the distance. This steps over hidden
    // cells, and a distance past the sheet ends in the last cell, as `walk` does.
    locate(distance: number) {
      while (starts.length < limit && starts[starts.length - 1]! <= distance) extend();
      let low = 0;
      let high = starts.length - 1;
      while (low < high) {
        const middle = (low + high + 1) >> 1;
        if (starts[middle]! <= distance) low = middle;
        else high = middle - 1;
      }
      return [low, Math.max(0, Math.min(distance - starts[low]!, size(low)))] as const;
    },
  };
}
function axes(sheet: AnchorWorksheet) {
  return {
    x: axis((col) => shownWidth(sheet, col), MAX_COLUMNS),
    y: axis((row) => shownHeight(sheet, row), MAX_ROWS),
  };
}

/** @internal Where corners of this sheet stand, in EMU from its top left. */
export function sheetPoints(sheet: AnchorWorksheet) {
  const { x, y } = axes(sheet);
  return (at: NativePosition) => ({
    x: x.point(at.nativeCol, at.nativeColOff),
    y: y.point(at.nativeRow, at.nativeRowOff),
  });
}

// Both ends of a length that starts in a cell. A length that would pass the end
// of the sheet ends there and starts earlier.
function span(
  side: ReturnType<typeof axis>,
  index: number,
  offset: number,
  length: number,
  limit: number,
  size: (index: number) => number,
) {
  const distance = side.start(index) + ((size(index) && offset) + length);
  const to = side.locate(distance);
  if (to[0] !== limit - 1 || to[1] < size(limit - 1)) return { from: [index, offset], to } as const;
  return { from: side.locate(side.start(limit - 1) + size(limit - 1) - length), to } as const;
}

/**
 * @internal Both corners of boxes of a size in EMU, kept inside the grid. Like
 * `farCorner`, but the sheet is walked only once for all boxes.
 */
export function sheetBoxes(sheet: AnchorWorksheet) {
  const { x, y } = axes(sheet);
  const width = (col: number) => shownWidth(sheet, col);
  const height = (row: number) => shownHeight(sheet, row);
  return (
    start: NativePosition,
    across: number,
    down: number,
  ): [NativePosition, NativePosition] => {
    const h = span(x, start.nativeCol, start.nativeColOff, across, MAX_COLUMNS, width);
    const v = span(y, start.nativeRow, start.nativeRowOff, down, MAX_ROWS, height);
    const corner = (end: 'from' | 'to'): NativePosition => ({
      nativeCol: h[end][0]!,
      nativeColOff: h[end][1]!,
      nativeRow: v[end][0]!,
      nativeRowOff: v[end][1]!,
    });
    return [corner('from'), corner('to')];
  };
}

// Moving an anchor a fraction past the first cell stops at the sheet edge.
// ExcelJS would keep a negative cell index, which Excel cannot open.
const atEdge = (value: number) => (value < 0 && value > -1 ? 0 : value);

const nativeFields = ['nativeCol', 'nativeRow', 'nativeColOff', 'nativeRowOff'] as const;

export class Anchor implements IAnchor {
  // Optional, so that an object literal still fits Partial<Anchor>.
  declare readonly ['constructor']: Function & Partial<Pick<typeof Anchor, 'asInstance'>>;
  static asInstance(): undefined;
  static asInstance<T extends object | null | undefined>(
    model: T,
  ): T extends null | undefined ? T : Anchor;
  static asInstance(model?: object | null) {
    return model == null || model instanceof Anchor ? model : new Anchor(model);
  }

  // The scaling worksheet can change independently of the drawing owner.
  declare worksheet: AnchorWorksheet | undefined;
  #worksheet: AnchorWorksheet | undefined;
  static readonly #scale = {
    enumerable: true,
    get(this: Anchor) {
      return this.#worksheet;
    },
    set(this: Anchor, value: AnchorWorksheet | undefined) {
      if (value !== undefined) checkScale(value);
      this.#worksheet = value;
    },
  };
  #position: NativePosition;
  declare nativeCol: number;
  declare nativeRow: number;
  declare nativeColOff: number;
  declare nativeRowOff: number;

  // Keep the native fields enumerable on each anchor while sharing the
  // accessors. Validate a complete proposed position before replacing it.
  static readonly #fields = Object.fromEntries(
    nativeFields.map((key) => [
      key,
      {
        enumerable: true,
        get(this: Anchor) {
          return this.#position[key];
        },
        set(this: Anchor, value: number) {
          this.model = { ...this.#position, [key]: value };
        },
      },
    ]),
  );

  constructor(model?: IAnchor | object);
  constructor(worksheet: AnchorWorksheet, model: FractionalPosition | NativePosition);
  constructor(
    ...args:
      | [model?: object | undefined]
      | [worksheet: AnchorWorksheet, model: FractionalPosition | NativePosition]
  ) {
    let worksheet: AnchorWorksheet | undefined;
    let model: FractionalPosition | NativePosition;
    if (args.length === 2) [worksheet, model] = args;
    else {
      const [input] = args;
      // A worksheet alone places the anchor at its origin.
      if (input && typeof input === 'object' && isScale(input)) {
        worksheet = input;
        model = { col: 0, row: 0 };
      } else model = standalonePosition(input);
    }
    Object.defineProperty(this, 'worksheet', Anchor.#scale);
    this.worksheet = worksheet;
    this.#position = checkedPosition(
      'nativeCol' in model
        ? model
        : {
            ...columnPosition(worksheet, model.col),
            ...rowPosition(worksheet, model.row),
          },
    );
    Object.defineProperties(this, Anchor.#fields);
    Object.freeze(this);
  }

  /** The width of the anchor's column in EMU, also while it is hidden. */
  get colWidth(): number {
    return colWidth(this.worksheet, this.nativeCol);
  }
  /** The height of the anchor's row in EMU, also while it is hidden. */
  get rowHeight(): number {
    return rowHeight(this.worksheet, this.nativeRow);
  }
  get col(): number {
    const width = this.colWidth;
    return this.nativeCol + (width && Math.min(width - 1, this.nativeColOff) / width);
  }
  set col(value: number) {
    this.model = { ...this.#position, ...columnPosition(this.worksheet, atEdge(value)) };
  }
  get row(): number {
    const height = this.rowHeight;
    return this.nativeRow + (height && Math.min(height - 1, this.nativeRowOff) / height);
  }
  set row(value: number) {
    this.model = { ...this.#position, ...rowPosition(this.worksheet, atEdge(value)) };
  }

  get model(): NativePosition {
    return { ...this.#position };
  }
  set model(value: NativePosition) {
    this.#position = checkedPosition(value);
  }
}
