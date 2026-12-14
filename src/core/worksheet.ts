import { checkColumn, checkRow, MAX_COLUMNS, parseAddress } from './address.js';
import { checkText, type Cell } from './cell.js';
import { Row, type RowValues } from './row.js';

export interface ColumnDefinition {
  readonly key?: string;
  readonly header?: string;
  readonly width?: number;
}

export class Worksheet {
  readonly #rows = new Map<number, Row>();
  readonly #keys = new Map<string, number>();
  #columns: readonly ColumnDefinition[] = Object.freeze([]);
  #lastRow = 0;

  constructor(
    readonly id: number,
    readonly name: string,
  ) {
    if (
      typeof name !== 'string' ||
      !name.isWellFormed() ||
      name.length < 1 ||
      name.length > 31 ||
      /[*?:/\\[\]\p{Cc}\uFFFE\uFFFF]/u.test(name) ||
      name.startsWith("'") ||
      name.endsWith("'") ||
      name.toLowerCase() === 'history'
    ) {
      throw new RangeError('Invalid worksheet name');
    }
    Object.freeze(this);
  }

  get columns(): readonly ColumnDefinition[] {
    return this.#columns;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
    const keys = new Map<string, number>();
    const columns = definitions.map((definition, index) => {
      const column = Object.freeze({ ...definition });
      const { key, header, width } = column;
      if (key !== undefined) {
        if (typeof key !== 'string' || !key || keys.has(key))
          throw new RangeError('Invalid or duplicate column key');
        keys.set(key, index + 1);
      }
      if (width !== undefined && (!Number.isFinite(width) || width <= 0 || width > 255)) {
        throw new RangeError('Column width must be greater than 0 and at most 255');
      }
      if (header !== undefined) checkText(header);
      return column;
    });

    // Existing rows resolve keys through this same map, even after reconfiguration.
    this.#columns = Object.freeze(columns);
    this.#keys.clear();
    for (const [key, col] of keys) this.#keys.set(key, col);
    columns.forEach(({ header }, index) => {
      if (header !== undefined) this.getCell(1, index + 1).value = header;
    });
  }

  get rowCount(): number {
    return this.#lastRow;
  }

  findRow(row: number): Row | undefined {
    return this.#rows.get(row);
  }

  getRow(row: number): Row {
    checkRow(row);
    return this.#rows.get(row) ?? this.#createRow(row);
  }

  addRow(values: RowValues): Row {
    const number = this.#lastRow + 1;
    checkRow(number);
    return this.#createRow(number, values);
  }

  #createRow(number: number, values?: RowValues): Row {
    const row = new Row(number, this.#keys, values);
    this.#rows.set(number, row);
    this.#lastRow = Math.max(this.#lastRow, number);
    return row;
  }

  getCell(address: string): Cell;
  getCell(row: number, column: number): Cell;
  getCell(address: string | number, column?: number): Cell {
    if (typeof address === 'string') {
      const { row, col } = parseAddress(address);
      return this.getRow(row).getCell(col);
    }
    if (column === undefined) throw new TypeError('Missing column number');
    checkColumn(column);
    return this.getRow(address).getCell(column);
  }

  eachRow(visit: (row: Row, number: number) => void): void {
    const rows = [...this.#rows.values()].sort((a, b) => a.number - b.number);
    for (const row of rows) {
      if (row.hasValues) visit(row, row.number);
    }
  }
}
