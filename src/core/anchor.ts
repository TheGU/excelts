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

function colWidth(sheet: Worksheet | undefined, col: number): number {
  const column = sheet?.existingColumn(col + 1);
  return column?.isCustomWidth ? Math.max(1, Math.floor(column.width! * 10000)) : 640000;
}
function rowHeight(sheet: Worksheet | undefined, row: number): number {
  const height = sheet?.findRow(row + 1)?.height;
  return height ? Math.max(1, Math.floor(height * 10000)) : 180000;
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
  const { nativeCol, nativeRow, nativeColOff, nativeRowOff } = position;
  for (const n of [nativeCol, nativeRow, nativeColOff, nativeRowOff])
    if (!Number.isSafeInteger(n) || n < 0) throw new RangeError('Invalid native anchor position');
  if (nativeCol > MAX_COLUMNS || nativeRow > MAX_ROWS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  if ((nativeRow === MAX_ROWS && nativeRowOff) || (nativeCol === MAX_COLUMNS && nativeColOff))
    throw new RangeError('Invalid anchor endpoint');
  return { nativeCol, nativeRow, nativeColOff, nativeRowOff };
}

function columnPosition(sheet: Worksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_COLUMNS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeCol = Math.floor(value);
  return { nativeCol, nativeColOff: Math.floor((value - nativeCol) * colWidth(sheet, nativeCol)) };
}

function rowPosition(sheet: Worksheet | undefined, value: number) {
  if (!Number.isFinite(value) || value < 0 || value > MAX_ROWS)
    throw new RangeError('Anchor position is outside the worksheet grid');
  const nativeRow = Math.floor(value);
  return { nativeRow, nativeRowOff: Math.floor((value - nativeRow) * rowHeight(sheet, nativeRow)) };
}

const nativeFields = ['nativeCol', 'nativeRow', 'nativeColOff', 'nativeRowOff'] as const;

export class Anchor implements IAnchor {
  declare readonly ['constructor']: typeof Anchor;
  static asInstance(): undefined;
  static asInstance<T extends object | null | undefined>(
    model: T,
  ): T extends null | undefined ? T : Anchor;
  static asInstance(model?: object | null) {
    return model == null || model instanceof Anchor ? model : new Anchor(model);
  }

  // The scaling worksheet can change independently of the drawing owner.
  declare worksheet: Worksheet | undefined;
  #worksheet: Worksheet | undefined;
  static readonly #scale = {
    enumerable: true,
    get(this: Anchor) {
      return this.#worksheet;
    },
    set(this: Anchor, value: Worksheet | undefined) {
      if (value !== undefined && !(value instanceof Worksheet))
        throw new TypeError('Expected an anchor worksheet');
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
  constructor(worksheet: Worksheet, model: FractionalPosition | NativePosition);
  constructor(
    ...args:
      | [model?: object | undefined]
      | [worksheet: Worksheet, model: FractionalPosition | NativePosition]
  ) {
    const worksheet = args.length === 2 ? args[0] : undefined;
    const model = args.length === 2 ? args[1] : standalonePosition(args[0]);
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
    this.model = { ...this.#position, ...columnPosition(this.worksheet, value) };
  }
  get row(): number {
    const height = this.rowHeight;
    return this.nativeRow + Math.min(height - 1, this.nativeRowOff) / height;
  }
  set row(value: number) {
    this.model = { ...this.#position, ...rowPosition(this.worksheet, value) };
  }

  get model(): NativePosition {
    return { ...this.#position };
  }
  set model(value: NativePosition) {
    this.#position = checkedPosition(value);
  }
}
