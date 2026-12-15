import { Range } from './range.js';
import { checkText, snapshotValue } from './value.js';
import { copyStyle } from './style.js';
import type { Worksheet } from './worksheet.js';
import { parseAddress } from './address.js';

import type { CellValue, FormulaResult } from './value.js';
import type { Style } from './style.js';

export interface TableStyleProperties {
  theme?: string | null;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
}
export interface TableColumnProperties {
  name: string;
  filterButton?: boolean;
  totalsRowLabel?: string;
  totalsRowFunction?:
    | 'none'
    | 'average'
    | 'countNums'
    | 'count'
    | 'max'
    | 'min'
    | 'stdDev'
    | 'var'
    | 'sum'
    | 'custom';
  totalsRowFormula?: string;
  totalsRowResult?: FormulaResult;
  style?: Style;
}
export type TableColumn = TableColumnProperties;
export interface TableProperties {
  name: string;
  displayName?: string;
  ref: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  style?: TableStyleProperties;
  columns: readonly TableColumnProperties[];
  rows: readonly (readonly CellValue[])[];
}
export interface TableMetadata {
  name: string;
  displayName: string;
  tableRef: string;
  headerRow: boolean;
  totalsRow: boolean;
  style: TableStyleProperties;
  columns: readonly TableColumnProperties[];
}

const functions = {
  average: 101,
  countNums: 102,
  count: 103,
  max: 104,
  min: 105,
  stdDev: 107,
  var: 110,
  sum: 109,
};
function tableName(value: string): string {
  checkText(value);
  if (
    value.length > 255 ||
    !/^[_\p{L}][_.\p{L}\p{N}]*$/u.test(value) ||
    /^(?:R|C|R\d+C\d+)$/i.test(value)
  )
    throw new RangeError('Invalid table name');
  try {
    parseAddress(value);
  } catch {
    return value;
  }
  throw new RangeError('A cell address cannot be a table name');
}
function checkedStyle(style: TableStyleProperties): TableStyleProperties {
  const {
    theme = 'TableStyleMedium2',
    showFirstColumn = false,
    showLastColumn = false,
    showRowStripes = false,
    showColumnStripes = false,
  } = style;
  if (
    theme !== null &&
    (typeof theme !== 'string' ||
      !/^TableStyle(?:Light(?:[1-9]|1\d|2[01])|Medium(?:[1-9]|1\d|2[0-8])|Dark(?:[1-9]|1[01]))$/.test(
        theme,
      ))
  )
    throw new RangeError('Invalid table theme');
  if (
    [showFirstColumn, showLastColumn, showRowStripes, showColumnStripes].some(
      (v) => typeof v !== 'boolean',
    )
  )
    throw new TypeError('Invalid table style flag');
  return { theme, showFirstColumn, showLastColumn, showRowStripes, showColumnStripes };
}
function position(index: number, count: number, limit: number): void {
  if (
    !Number.isSafeInteger(index) ||
    index < 0 ||
    !Number.isSafeInteger(count) ||
    count < 0 ||
    index + count > limit
  )
    throw new RangeError('Invalid table index');
}
function checkedRow(row: readonly CellValue[], width: number): CellValue[] {
  if (!Array.isArray(row) || row.length !== width)
    throw new RangeError('Table row does not match the column count');
  return Array.from(row, (v) => snapshotValue(v ?? null));
}
function checkedColumn(
  column: TableColumnProperties,
  index: number,
  name: string,
): TableColumnProperties {
  const { filterButton = false, totalsRowFunction: operation, totalsRowLabel, style } = column;
  checkText(column.name);
  if (!column.name.trim() || column.name.length > 255 || typeof filterButton !== 'boolean')
    throw new RangeError('Invalid table column');
  const result: TableColumnProperties = { name: column.name, filterButton };
  if (style) result.style = copyStyle(style);
  if (totalsRowLabel !== undefined) {
    checkText(totalsRowLabel);
    result.totalsRowLabel = totalsRowLabel;
  } else if (!index && !operation) result.totalsRowLabel = 'Total';
  if (operation === 'custom') {
    if (!column.totalsRowFormula) throw new RangeError('Custom total requires a formula');
    result.totalsRowFormula = column.totalsRowFormula;
  } else if (operation !== undefined && operation !== 'none') {
    if (!Object.hasOwn(functions, operation)) throw new RangeError('Unknown table total');
    const field = column.name.replace(/[\[\]'#@]/g, "'$&");
    result.totalsRowFormula = `SUBTOTAL(${functions[operation]},${name}[${field}])`;
  }
  if (operation) result.totalsRowFunction = operation;
  else if (index) result.totalsRowFunction = 'none';
  if (result.totalsRowFormula) {
    const value = snapshotValue({
      formula: result.totalsRowFormula,
      ...(column.totalsRowResult !== undefined && { result: column.totalsRowResult }),
    });
    if (value && typeof value === 'object' && 'result' in value && value.result !== undefined)
      result.totalsRowResult = value.result;
  }
  return result;
}

interface Layout {
  metadata: TableMetadata;
  range: Range;
  rows: CellValue[][];
}
export class Table {
  name: string;
  displayName: string;
  ref: string;
  headerRow: boolean;
  totalsRow: boolean;
  style: TableStyleProperties;
  columns: TableColumnProperties[];
  rows: CellValue[][];
  readonly #sheet: Worksheet;
  #layout: Layout | undefined;
  #detached = false;
  constructor(sheet: Worksheet, options: TableProperties) {
    this.#sheet = sheet;
    this.name = options.name;
    this.displayName = options.displayName ?? options.name;
    this.ref = options.ref;
    this.headerRow = options.headerRow ?? true;
    this.totalsRow = options.totalsRow ?? false;
    this.style = checkedStyle(options.style ?? {});
    this.columns = options.columns.map((c) => ({ ...c }));
    this.rows = options.rows.map((row) => Array.from(row));
  }
  get width(): number {
    return this.columns.length;
  }
  get height(): number {
    return this.rows.length;
  }
  get filterHeight(): number {
    return this.height + Number(this.headerRow);
  }
  get tableHeight(): number {
    return this.filterHeight + Number(this.totalsRow);
  }
  get theme() {
    return this.style.theme;
  }
  set theme(value: string | null | undefined) {
    if (value === undefined) delete this.style.theme;
    else this.style.theme = value;
  }
  get showFirstColumn() {
    return this.style.showFirstColumn ?? false;
  }
  set showFirstColumn(value: boolean) {
    this.style.showFirstColumn = value;
  }
  get showLastColumn() {
    return this.style.showLastColumn ?? false;
  }
  set showLastColumn(value: boolean) {
    this.style.showLastColumn = value;
  }
  get showRowStripes() {
    return this.style.showRowStripes ?? false;
  }
  set showRowStripes(value: boolean) {
    this.style.showRowStripes = value;
  }
  get showColumnStripes() {
    return this.style.showColumnStripes ?? false;
  }
  set showColumnStripes(value: boolean) {
    this.style.showColumnStripes = value;
  }
  getColumn(index: number): TableColumn {
    position(index, 1, this.columns.length);
    return this.columns[index]!;
  }
  addRow(values: readonly CellValue[], index = this.rows.length): void {
    position(index, 0, this.rows.length);
    this.rows.splice(index, 0, checkedRow(values, this.columns.length));
  }
  removeRows(index: number, count = 1): void {
    position(index, count, this.rows.length);
    this.rows.splice(index, count);
  }
  addColumn(
    column: TableColumnProperties,
    values: readonly CellValue[],
    index = this.columns.length,
  ): void {
    position(index, 0, this.columns.length);
    const data = checkedRow(values, this.rows.length);
    this.columns.splice(index, 0, { ...column });
    this.rows.forEach((row, i) => row.splice(index, 0, data[i]!));
  }
  removeColumns(index: number, count = 1): void {
    position(index, count, this.columns.length);
    if (count === this.columns.length) throw new RangeError('A table needs at least one column');
    this.columns.splice(index, count);
    for (const row of this.rows) row.splice(index, count);
  }
  /** @internal */
  get metadata(): TableMetadata {
    return this.#layout!.metadata;
  }
  /** @internal */
  get range(): Range {
    return this.#layout!.range;
  }
  /** @internal */
  detach(): void {
    this.#detached = true;
  }
  #prepare(importing: boolean): Layout {
    if (this.#detached) throw new Error('Detached table');
    const name = tableName(this.name),
      displayName = tableName(this.displayName);
    const { row, col } = parseAddress(this.ref);
    const { headerRow, totalsRow } = this;
    if (typeof headerRow !== 'boolean' || typeof totalsRow !== 'boolean')
      throw new TypeError('Invalid table row flag');
    if (!this.columns.length || (!headerRow && !this.rows.length))
      throw new RangeError('Empty table');
    const range = new Range(
      row,
      col,
      row + this.rows.length + Number(headerRow) + Number(totalsRow) - 1,
      col + this.columns.length - 1,
    );
    this.#sheet.checkTable(this, name, displayName, range, importing);
    const keys = new Set<string>();
    const columns = Array.from(this.columns, (c, i) => {
      const column = checkedColumn(c, i, name);
      const key = column.name.toLowerCase();
      if (keys.has(key)) throw new RangeError('Duplicate table column');
      keys.add(key);
      return column;
    });
    const rows = Array.from(this.rows, (r) => checkedRow(r, columns.length));
    return {
      range,
      rows,
      metadata: {
        name,
        displayName,
        tableRef: range.range,
        headerRow,
        totalsRow,
        columns,
        style: checkedStyle(this.style),
      },
    };
  }
  /** @internal Attach imported metadata without rewriting any worksheet cell. */
  initialize(importing: boolean): void {
    const layout = this.#prepare(importing);
    if (!importing) this.#apply(layout);
    this.#publish(layout);
  }
  #publish(layout: Layout): void {
    this.#layout = layout;
    this.ref = layout.range.tl;
    this.columns = layout.metadata.columns.map((c) => ({ ...c }));
    this.rows = layout.rows;
    this.style = { ...layout.metadata.style };
  }
  #apply({ range, metadata, rows }: Layout): void {
    const { columns, headerRow, totalsRow } = metadata;
    const previous = this.#layout?.range;
    if (previous) {
      for (let row = previous.top; row <= previous.bottom; row++)
        for (let col = previous.left; col <= previous.right; col++) {
          if (!range.contains(row, col)) {
            const cell = this.#sheet.findCell(row, col);
            if (cell) cell.value = null;
          }
        }
    }
    const write = (row: number, i: number, value: CellValue) => {
      const cell = this.#sheet.getCell(row, range.left + i);
      cell.value = value;
      const style = columns[i]!.style;
      if (style) cell.style = style;
    };
    if (headerRow) columns.forEach((column, i) => write(range.top, i, column.name));
    rows.forEach((row, n) =>
      row.forEach((value, i) => write(range.top + Number(headerRow) + n, i, value)),
    );
    if (totalsRow)
      columns.forEach((column, i) => {
        const { totalsRowFormula: formula, totalsRowResult: result } = column;
        write(
          range.bottom,
          i,
          formula
            ? { formula, ...(result !== undefined && { result }) }
            : (column.totalsRowLabel ?? null),
        );
      });
  }
  commit(): void {
    this.initialize(false);
  }
}
