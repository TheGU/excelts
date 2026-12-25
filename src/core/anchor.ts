import { Worksheet } from './worksheet.js';
import { MAX_COLUMNS, MAX_ROWS } from './address.js';

export interface IAnchor {
  col: number;
  row: number;
  nativeCol: number;
  nativeRow: number;
  nativeColOff: number;
  nativeRowOff: number;
}

type ScaleColumn = { readonly isCustomWidth: boolean; width?: number | undefined };
type ScaleRow = { height?: number | undefined };

/** Common worksheet dimensions used for fractional edits across library copies. */
export interface AnchorWorksheet {
  readonly id: number;
  readonly name: string;
  readonly columns: readonly Partial<ScaleColumn>[] | null;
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

function scaledSize(size: number | undefined): number {
  if (size === undefined || !Number.isFinite(size) || size <= 0)
    throw new RangeError('Invalid anchor worksheet dimension');
  return Math.max(1, Math.floor(size * 10000));
}

function colWidth(sheet: AnchorWorksheet | undefined, col: number): number {
  // Access existing columns only. ExcelJS returns null before the first column.
  const column = sheet instanceof Worksheet ? sheet.existingColumn(col + 1) : sheet?.columns?.[col];
  if (!column?.isCustomWidth) return 640000;
  // A hidden worksheet column can have no width. Offsets inside it collapse to zero.
  return sheet instanceof Worksheet && column.width === 0 ? 1 : scaledSize(column.width);
}
function rowHeight(sheet: AnchorWorksheet | undefined, row: number): number {
  // Prefer the sparse lookup, which does not create the row.
  const found = sheet?.findRow ? sheet.findRow(row + 1) : sheet?.getRow(row + 1);
  return found?.height === undefined ? 180000 : scaledSize(found.height);
}

type FractionalPosition = Pick<IAnchor, 'col' | 'row'>;
type NativePosition = Pick<IAnchor, 'nativeCol' | 'nativeRow' | 'nativeColOff' | 'nativeRowOff'>;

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

function columnPosition(sheet: AnchorWorksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_COLUMNS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeCol = Math.floor(value);
  return { nativeCol, nativeColOff: Math.floor((value - nativeCol) * colWidth(sheet, nativeCol)) };
}

function rowPosition(sheet: AnchorWorksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_ROWS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeRow = Math.floor(value);
  return { nativeRow, nativeRowOff: Math.floor((value - nativeRow) * rowHeight(sheet, nativeRow)) };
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

  get colWidth(): number {
    return colWidth(this.worksheet, this.nativeCol);
  }
  get rowHeight(): number {
    return rowHeight(this.worksheet, this.nativeRow);
  }
  get col(): number {
    const width = this.colWidth;
    return this.nativeCol + Math.min(width - 1, this.nativeColOff) / width;
  }
  set col(value: number) {
    this.model = { ...this.#position, ...columnPosition(this.worksheet, atEdge(value)) };
  }
  get row(): number {
    const height = this.rowHeight;
    return this.nativeRow + Math.min(height - 1, this.nativeRowOff) / height;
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
