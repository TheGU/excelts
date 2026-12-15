import { DataValidations } from './validation.js';
import { pageSetup, type PageSetup, type RowBreak } from './page-setup.js';
import type { HeaderFooter } from './header-footer.js';
import { filterRange, type AutoFilter } from './filter.js';
import { sheetProperties, type WorksheetProperties } from './properties.js';
import type { Workbook } from '../workbook.js';
import { normalizeViews, type WorksheetView } from './views.js';
import { snapshotValue, type CellValue, type FormulaResult } from './value.js';
import { Range, type Location } from './range.js';
import { checkColumn, checkRow, columnNumber, MAX_COLUMNS, parseAddress } from './address.js';
import type { Cell } from './cell.js';
import { Column, type ColumnDefinition } from './column.js';
import { Row, type RowValues } from './row.js';

export type WorksheetState = 'visible' | 'hidden' | 'veryHidden';
type RowVisitor = (row: Row, number: number) => void;

export class Worksheet {
  readonly dataValidations = new DataValidations();
  readonly properties: WorksheetProperties;
  readonly rowBreaks: RowBreak[] = [];
  #page = pageSetup();
  get pageSetup(): PageSetup {
    return this.#page;
  }
  set pageSetup(settings: Partial<PageSetup>) {
    this.#page = pageSetup(settings);
  }
  #headerFooter: HeaderFooter = {};
  get headerFooter(): HeaderFooter {
    return this.#headerFooter;
  }
  set headerFooter(value: HeaderFooter) {
    this.#headerFooter = { ...value };
  }

  #filter: string | undefined;
  get autoFilter(): AutoFilter | undefined {
    return this.#filter;
  }
  set autoFilter(value: AutoFilter | undefined) {
    this.#filter = value === undefined ? undefined : filterRange(value);
  }

  readonly #merges = new Map<Range, Cell>();
  readonly #rows = new Map<number, Row>();
  readonly #keys = new Map<string, number>();
  #columns: Column[] = [];
  #lastRow = 0;
  #views: readonly WorksheetView[] = Object.freeze([]);

  get views(): readonly WorksheetView[] {
    return this.#views;
  }
  set views(views: readonly WorksheetView[]) {
    this.#views = normalizeViews(views);
  }

  #name: string;
  #state: WorksheetState = 'visible';
  readonly #book: Workbook;

  constructor(
    workbook: Workbook,
    readonly id: number,
    name: string,
    properties?: Partial<WorksheetProperties>,
  ) {
    this.properties = sheetProperties(properties);
    this.#book = workbook;
    this.#name = Worksheet.#checkedName(name);
    Object.freeze(this);
  }

  get workbook(): Workbook {
    return this.#book;
  }
  get name(): string {
    return this.#name;
  }
  set name(name: string) {
    const next = Worksheet.#checkedName(name);
    if (
      this.workbook.worksheets.some(
        (sheet) => sheet !== this && sheet.name.toLowerCase() === next.toLowerCase(),
      )
    )
      throw new Error('Duplicate worksheet name');
    this.#name = next;
  }
  get state(): WorksheetState {
    return this.#state;
  }
  set state(state: WorksheetState) {
    if (!['visible', 'hidden', 'veryHidden'].includes(state))
      throw new RangeError('Invalid worksheet state');
    this.#state = state;
  }
  destroy(): void {
    this.workbook.removeWorksheetEx(this);
  }
  static #checkedName(name: string): string {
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
    return name;
  }

  get columns(): readonly Column[] {
    return this.#columns.slice();
  }

  getColumn(column: number | string): Column {
    const number =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    checkColumn(number);
    while (this.#columns.length < number)
      this.#columns.push(new Column(this, this.#columns.length + 1));
    return this.#columns[number - 1]!;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
    const keys = new Map<string, number>();
    const columns = Array.from(definitions, (definition, index) => {
      const column = new Column(this, index + 1, definition);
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
    for (const column of columns) column.applyHeader();
  }
  /** @internal */
  existingColumn(n: number): Column | undefined {
    return this.#columns[n - 1];
  }

  getColumnKey(key: string): Column | undefined {
    const n = this.#keys.get(key);
    return n === undefined ? undefined : this.#columns[n - 1];
  }
  setColumnKey(key: string, column: Column): void {
    if (!key || typeof key !== 'string' || this.existingColumn(column.number) !== column)
      throw new RangeError('Invalid column key or owner');
    const existing = this.getColumnKey(key);
    if (existing && existing !== column) throw new RangeError('Duplicate column key');
    this.#keys.set(key, column.number);
  }
  deleteColumnKey(key: string): void {
    this.#keys.delete(key);
  }
  eachColumnKey(visit: (column: Column, key: string) => void): void {
    for (const [key, n] of [...this.#keys]) visit(this.#columns[n - 1]!, key);
  }
  /** @internal */
  changeColumnKey(column: Column, key: string | undefined): void {
    if (this.existingColumn(column.number) !== column) throw new RangeError('Detached column');
    if (key !== undefined) this.setColumnKey(key, column);
    if (column.key !== undefined && column.key !== key && this.getColumnKey(column.key) === column)
      this.deleteColumnKey(column.key);
  }

  fillFormula(
    target: string | Location | Range,
    formula: string,
    results?:
      | readonly FormulaResult[]
      | readonly (readonly FormulaResult[])[]
      | ((row: number, col: number) => FormulaResult | undefined),
    shareType: 'shared' | 'array' = 'shared',
  ): void {
    const range =
      typeof target === 'string'
        ? Range.parse(target)
        : new Range(target.top, target.left, target.bottom, target.right);
    for (const merge of this.#merges.keys())
      if (merge.intersects(range)) throw new Error('Unmerge cells before filling formulas');
    const { top, left, bottom, right, tl, range: ref } = range;
    const pending: CellValue[] = [];
    const matrix = typeof results !== 'function' && Array.isArray(results?.[0]);
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        const result =
          typeof results === 'function'
            ? results(r, c)
            : matrix
              ? (results as readonly (readonly FormulaResult[])[])[r - top]?.[c - left]
              : (results as readonly FormulaResult[] | undefined)?.[pending.length];
        const cache = result === undefined ? {} : { result };
        const value =
          pending.length === 0
            ? { formula, shareType, ref, ...cache }
            : shareType === 'shared'
              ? { sharedFormula: tl, ...cache }
              : (result ?? null);
        pending.push(snapshotValue(value));
      }
    }
    let index = 0;
    for (let row = top; row <= bottom; row++) {
      for (let col = left; col <= right; col++) this.getCell(row, col).value = pending[index++]!;
    }
  }

  /** @internal */
  get mergedRanges(): readonly Range[] {
    return [...this.#merges.keys()];
  }

  *#existingCells(range: Range): Generator<Cell> {
    for (const row of this.#rows.values()) {
      if (row.number < range.top || row.number > range.bottom) continue;
      for (const cell of row.allocatedCells()) {
        if (range.contains(cell.row, cell.col)) yield cell;
      }
    }
  }

  mergeCells(address: string): void;
  mergeCells(top: number, left: number, bottom: number, right: number): void;
  mergeCells(...args: [string] | [number, number, number, number]): void {
    const range = args.length === 1 ? Range.parse(args[0]) : new Range(...args);
    if (range.top === range.bottom && range.left === range.right)
      throw new RangeError('Merge needs at least two cells');
    for (const existing of this.#merges.keys()) {
      if (existing.intersects(range)) throw new Error('Overlapping merged ranges');
    }
    // Validate first, then connect only allocated cells. Future cells link on access.
    const cells = [...this.#existingCells(range)];
    for (const cell of cells) {
      if ((cell.row !== range.top || cell.col !== range.left) && cell.used)
        throw new Error('Merge would discard cell content or formatting');
    }
    const anchor = this.getCell(range.top, range.left);
    this.#merges.set(range, anchor);
    anchor.setAnchor(anchor);
    for (const cell of cells) cell.setAnchor(anchor);
    this.#lastRow = Math.max(this.#lastRow, range.bottom);
  }

  unMergeCells(address: string): void {
    const target = Range.parse(address);
    for (const range of this.#merges.keys()) {
      if (!range.intersects(target)) continue;
      for (const cell of this.#existingCells(range)) cell.setAnchor(undefined);
      this.#merges.delete(range);
    }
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
    for (const range of this.#merges.keys()) {
      top = Math.min(top, range.top);
      left = Math.min(left, range.left);
      bottom = Math.max(bottom, range.bottom);
      right = Math.max(right, range.right);
    }
    return bottom ? new Range(top, left, bottom, right) : new Range(1, 1, 1, 1);
  }

  get hasMerges(): boolean {
    return this.#merges.size > 0;
  }
  get lastRow(): Row | undefined {
    return this.#rows.get(this.#lastRow);
  }
  get lastColumn(): Column | undefined {
    const count = this.columnCount;
    return count ? this.getColumn(count) : undefined;
  }
  get columnCount(): number {
    let last = 0;
    for (const row of this.#rows.values()) if (row.hasValues) last = Math.max(last, row.cellCount);
    return last;
  }
  get actualColumnCount(): number {
    const columns = new Set<number>();
    for (const row of this.#rows.values()) row.eachCell((_, col) => columns.add(col));
    return columns.size;
  }

  getSheetValues(): RowValues[] {
    const values: RowValues[] = [];
    for (const row of this.#rows.values()) values[row.number] = row.values;
    return values;
  }

  findRows(start: number, length: number): Row[] {
    checkRow(start);
    if (!Number.isSafeInteger(length)) throw new RangeError('Row count must be an integer');
    const count = Math.max(0, Math.min(length, this.rowCount - start + 1));
    const result = new Array<Row>(count);
    for (const [n, row] of this.#rows) if (n >= start && n < start + count) result[n - start] = row;
    return result;
  }

  findCell(address: string): Cell | undefined;
  findCell(row: number, column: number | string): Cell | undefined;
  findCell(address: string | number, column?: number | string): Cell | undefined {
    if (typeof address === 'string') {
      const { row, col } = parseAddress(address);
      return this.#rows.get(row)?.findCell(col);
    }
    checkRow(address);
    if (column === undefined) throw new TypeError('Missing column number');
    const col =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    checkColumn(col);
    return this.#rows.get(address)?.findCell(col);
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

  addRows(values: readonly RowValues[]): Row[] {
    if (!values.length) return [];
    checkRow(this.#lastRow + values.length);
    const rows = Array.from(
      values,
      (value, i) => new Row(this, this.#lastRow + i + 1, this.#keys, value, this.#merges),
    );
    for (const row of rows) this.#rows.set(row.number, row);
    this.#lastRow += rows.length;
    return rows;
  }

  addRow(values: RowValues): Row {
    const number = this.#lastRow + 1;
    checkRow(number);
    return this.#createRow(number, values);
  }

  #createRow(number: number, values?: RowValues): Row {
    const row = new Row(this, number, this.#keys, values, this.#merges);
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
