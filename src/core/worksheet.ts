import { Range } from './range.js';
import { checkColumn, checkRow, columnNumber, MAX_COLUMNS, parseAddress } from './address.js';
import type { Cell } from './cell.js';
import { Column, type ColumnDefinition } from './column.js';
import { Row, type RowValues } from './row.js';

type RowVisitor = (row: Row, number: number) => void;

export class Worksheet {
  readonly #rows = new Map<number, Row>();
  readonly #keys = new Map<string, number>();
  #columns: Column[] = [];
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

  get columns(): readonly Column[] {
    return this.#columns.slice();
  }

  getColumn(column: number | string): Column {
    const number =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    checkColumn(number);
    while (this.#columns.length < number) this.#columns.push(new Column(this.#columns.length + 1));
    return this.#columns[number - 1]!;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
    const keys = new Map<string, number>();
    const columns = Array.from(definitions, (definition, index) => {
      const column = new Column(index + 1, definition);
      if (column.key !== undefined) {
        if (keys.has(column.key)) throw new RangeError('Duplicate column key');
        keys.set(column.key, column.number);
      }
      return column;
    });

    // Existing rows resolve keys through this same map, even after reconfiguration.
    this.#columns = columns;
    this.#keys.clear();
    for (const [key, col] of keys) this.#keys.set(key, col);
    columns.forEach(({ header }, index) => {
      if (header !== undefined) this.getCell(1, index + 1).value = header;
    });
  }

  get dimensions(): Range {
    let top = Infinity,
      left = Infinity,
      bottom = 0,
      right = 0;
    for (const row of this.#rows.values()) {
      for (const cell of row.allocatedCells()) {
        if (!cell.used) continue;
        top = Math.min(top, cell.row);
        left = Math.min(left, cell.col);
        bottom = Math.max(bottom, cell.row);
        right = Math.max(right, cell.col);
      }
    }
    return bottom ? new Range(top, left, bottom, right) : new Range(1, 1, 1, 1);
  }

  get rowCount(): number {
    return this.#lastRow;
  }

  get actualRowCount(): number {
    let count = 0;
    for (const row of this.#rows.values()) if (row.hasValues) count++;
    return count;
  }

  getRows(start: number, length: number): Row[] | undefined {
    checkRow(start);
    if (!Number.isInteger(length)) throw new RangeError('Row count must be an integer');
    if (length < 1) return undefined;
    checkRow(start + length - 1);
    return Array.from({ length }, (_, index) => this.getRow(start + index));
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

  /** @internal Includes blank entries with formatting, without filling gaps. */
  allocatedRows(): Row[] {
    return [...this.#rows.values()].sort((a, b) => a.number - b.number);
  }

  eachRow(visit: RowVisitor): void;
  eachRow(options: { includeEmpty?: boolean }, visit: RowVisitor): void;
  eachRow(options: { includeEmpty?: boolean } | RowVisitor, callback?: RowVisitor): void {
    const visit = typeof options === 'function' ? options : callback!;
    if (typeof options !== 'function' && options.includeEmpty) {
      const last = this.rowCount;
      for (let row = 1; row <= last; row++) visit(this.getRow(row), row);
      return;
    }
    const rows = this.allocatedRows();
    for (const row of rows) {
      if (row.hasValues) visit(row, row.number);
    }
  }
}
