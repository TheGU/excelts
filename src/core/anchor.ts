import type { Worksheet } from './worksheet.js';
import { MAX_COLUMNS, MAX_ROWS } from './address.js';

export interface IAnchor {
  col: number;
  row: number;
  nativeCol: number;
  nativeRow: number;
  nativeColOff: number;
  nativeRowOff: number;
}

function colWidth(sheet: Worksheet, col: number): number {
  const column = sheet.existingColumn(col + 1);
  return column?.isCustomWidth ? Math.max(1, Math.floor(column.width! * 10000)) : 640000;
}
function rowHeight(sheet: Worksheet, row: number): number {
  const height = sheet.findRow(row + 1)?.height;
  return height ? Math.max(1, Math.floor(height * 10000)) : 180000;
}

type FractionalPosition = Pick<IAnchor, 'col' | 'row'>;
type NativePosition = Pick<IAnchor, 'nativeCol' | 'nativeRow' | 'nativeColOff' | 'nativeRowOff'>;

export class Anchor implements IAnchor {
  get col(): number {
    const width = colWidth(this.worksheet, this.nativeCol);
    return this.nativeCol + Math.min(width - 1, this.nativeColOff) / width;
  }
  get row(): number {
    const height = rowHeight(this.worksheet, this.nativeRow);
    return this.nativeRow + Math.min(height - 1, this.nativeRowOff) / height;
  }
  readonly nativeCol: number;
  readonly nativeRow: number;
  readonly nativeColOff: number;
  readonly nativeRowOff: number;

  constructor(
    readonly worksheet: Worksheet,
    model: FractionalPosition | NativePosition,
  ) {
    let nativeCol: number, nativeRow: number, nativeColOff: number, nativeRowOff: number;
    if (!('nativeCol' in model)) {
      if (
        !Number.isFinite(model.col) ||
        model.col < 0 ||
        model.col > MAX_COLUMNS ||
        !Number.isFinite(model.row) ||
        model.row < 0 ||
        model.row > MAX_ROWS
      )
        throw new RangeError('Anchor position is outside the worksheet grid');
      const col = Math.floor(model.col),
        row = Math.floor(model.row);
      nativeCol = col;
      nativeRow = row;
      nativeColOff = Math.floor((model.col - col) * colWidth(worksheet, col));
      nativeRowOff = Math.floor((model.row - row) * rowHeight(worksheet, row));
    } else {
      ({ nativeCol, nativeRow, nativeColOff, nativeRowOff } = model);
      if (nativeCol > MAX_COLUMNS || nativeRow > MAX_ROWS)
        throw new RangeError('Anchor position is outside the worksheet grid');
    }
    for (const n of [nativeCol, nativeRow, nativeColOff, nativeRowOff])
      if (!Number.isSafeInteger(n) || n < 0) throw new RangeError('Invalid native anchor position');
    this.nativeCol = nativeCol;
    this.nativeRow = nativeRow;
    this.nativeColOff = nativeColOff;
    this.nativeRowOff = nativeRowOff;
    if ((nativeRow === MAX_ROWS && nativeRowOff) || (nativeCol === MAX_COLUMNS && nativeColOff))
      throw new RangeError('Invalid anchor endpoint');
    Object.freeze(this);
  }

  get model(): NativePosition {
    return {
      nativeCol: this.nativeCol,
      nativeRow: this.nativeRow,
      nativeColOff: this.nativeColOff,
      nativeRowOff: this.nativeRowOff,
    };
  }
}
