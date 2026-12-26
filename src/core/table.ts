import { looseFlag } from './loose.js';
import { dateTime, isDate } from './date.js';
import {
  copyFilterValues,
  copyCustomFilters,
  type CustomFilters,
  type FilterValues,
} from './filter.js';
import { Range } from './range.js';
import {
  checkFormula,
  checkText,
  checkTooltip,
  formulaText,
  isFormulaFollower,
  isFormulaMaster,
  readValue,
  snapshotValue,
  checkCellImage,
  cloneValues,
  storeFormulaResult,
} from './value.js';
import { StylePatch } from './style.js';
import { namePattern } from './defined-name.js';
import type { Worksheet } from './worksheet.js';
import type { Row } from './row.js';
import { spliceSpan, type GridSplice } from './splice.js';
import { regroupedFormula, ungroupedFormula } from './formula-groups.js';
import { translateFormula } from './translate.js';
import { columnLabel, parseAddress } from './address.js';
import { checkedWidth } from './column.js';

import type { CellValue, DynamicArray, FormulaResult, StoredCellValue } from './value.js';
import type { EditableStyle, StyleInput } from './field-editor.js';

type DarkNumber = 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9 | 10 | 11;
type LightNumber = DarkNumber | 12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20 | 21;
type MediumNumber = LightNumber | 22 | 23 | 24 | 25 | 26 | 27 | 28;
type TableTheme =
  | `TableStyleDark${DarkNumber}`
  | `TableStyleLight${LightNumber}`
  | `TableStyleMedium${MediumNumber}`;

export function isTableTheme(value: unknown): value is TableTheme | null {
  return (
    value === null ||
    (typeof value === 'string' &&
      /^TableStyle(?:Light(?:[1-9]|1\d|2[01])|Medium(?:[1-9]|1\d|2[0-8])|Dark(?:[1-9]|1[01]))$/.test(
        value,
      ))
  );
}

export interface TableStyleProperties {
  theme?: TableTheme | null;
  showFirstColumn?: boolean;
  showLastColumn?: boolean;
  showRowStripes?: boolean;
  showColumnStripes?: boolean;
}
// Draft fields carry only column data. Handles reference a field without
// making the table owner part of the serializable model.
class TableField {
  constructor(input: ColumnInput) {
    this.name = input.name;
    for (const key of Object.keys(this) as (keyof TableField)[])
      if (Object.hasOwn(input, key)) Reflect.set(this, key, input[key]);
  }
  name: string;
  /** The width of the worksheet column. The next commit sets it once and clears it. */
  width?: number;
  filterButton?: boolean;
  /** List choices are metadata. A commit does not change which rows are hidden. */
  filters?: FilterValues;
  customFilters?: CustomFilters;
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
  /** Table metadata only. Body cells keep their own formulas and cached results. */
  calculatedColumnFormula?: string;
  calculatedColumnFormulaIsArray?: boolean;
  totalsRowFormula?: string;
  totalsRowResult?: FormulaResult;
  style?: EditableStyle;
}
export type TableColumnProperties = TableField;
// Options and committed metadata can carry read-only arrays. Handles expose live fields.
type ColumnInput = Omit<TableField, 'style'> & { style?: StyleInput };
export interface TableColumn extends TableColumnProperties {
  readonly table: Table;
  readonly column: TableColumnProperties;
  readonly index: number;
}

// Inserting columns moves fields, not handles. The index records the position
// at lookup, while property reads and writes follow the original draft field.
const columnKeys = Object.keys(new TableField({ name: '' })) as (keyof TableColumnProperties)[];
function columnHandle(table: Table, column: TableColumnProperties, index: number): TableColumn {
  const handle = { table, column, index } as TableColumn;
  for (const key of columnKeys) {
    Object.defineProperty(handle, key, {
      get: () => column[key],
      set: (value: unknown) => {
        if (!Reflect.set(column, key, value)) throw new TypeError('Cannot edit table column');
      },
    });
  }
  return Object.freeze(handle);
}

/** Use TableProperties<CellValue> for statically checked rows before import. */
export interface TableProperties<Value = unknown> {
  name: string;
  displayName?: string;
  ref: string;
  headerRow?: boolean;
  totalsRow?: boolean;
  style?: TableStyleProperties;
  columns: readonly ColumnInput[];
  rows: readonly (readonly Value[])[];
}
export interface TableStyleCopies {
  appearance(style: TableStyleProperties): TableStyleProperties;
  column(style: StyleInput): EditableStyle;
}

export interface TableMetadata {
  name: string;
  displayName: string;
  tableRef: string;
  headerRow: boolean;
  totalsRow: boolean;
  style: TableStyleProperties;
  columns: readonly ColumnInput[];
}

// Both names share a case-insensitive workbook namespace. A table may
// use the same name twice, but neither name can belong to another table.
export function registerTableNames(used: Set<string>, name: string, displayName: string): void {
  const key = name.toLowerCase();
  const label = displayName.toLowerCase();
  if (used.has(key) || used.has(label)) throw new RangeError('Duplicate table name');
  used.add(key);
  used.add(label);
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
/** @internal */
export function tableName(value: string): string {
  checkText(value);
  if (value.length > 255 || !namePattern.test(value) || /^(?:R|C|R\d+C\d+)$/i.test(value))
    throw new RangeError('Invalid table name');
  try {
    parseAddress(value);
  } catch {
    return value;
  }
  throw new RangeError('A cell address cannot be a table name');
}
function editableStyle(style: TableStyleProperties): TableStyleProperties {
  return Object.isExtensible(style) ? style : checkedTableStyle(style);
}

export function checkedTableStyle(
  style: TableStyleProperties,
  fillDefaults = false,
): TableStyleProperties {
  const input = {
    theme: style.theme,
    showFirstColumn: style.showFirstColumn,
    showLastColumn: style.showLastColumn,
    showRowStripes: style.showRowStripes,
    showColumnStripes: style.showColumnStripes,
  };
  // ExcelJS writes any theme name and no name for an empty one.
  let theme = input.theme === undefined ? 'TableStyleMedium2' : input.theme;
  if ((theme as unknown) === '') theme = null;
  if (theme !== null) {
    if (typeof theme !== 'string' || theme.length > 255)
      throw new RangeError('Invalid table theme');
    checkText(theme);
  }
  const [showFirstColumn, showLastColumn, showRowStripes, showColumnStripes] = [
    input.showFirstColumn,
    input.showLastColumn,
    input.showRowStripes,
    input.showColumnStripes,
  ].map((value) => looseFlag(value) ?? false) as [boolean, boolean, boolean, boolean];
  if (
    [showFirstColumn, showLastColumn, showRowStripes, showColumnStripes].some(
      (v) => typeof v !== 'boolean',
    )
  )
    throw new TypeError('Invalid table style flag');
  const snapshot = { theme, showFirstColumn, showLastColumn, showRowStripes, showColumnStripes };
  // Only supply missing values on the editable draft. Capture never writes
  // through a caller's properties or reads a getter a second time.
  if (fillDefaults) {
    for (const key of Object.keys(input) as (keyof TableStyleProperties)[]) {
      if (input[key] === undefined) Reflect.set(style, key, snapshot[key]);
    }
  }
  return snapshot;
}
// ExcelJS passes positions to Array.splice, which counts a negative one from
// the end, cuts it at the end and limits the count to what remains.
function spliceStart(index: number, length: number): number {
  const at = Math.trunc(Number(index)) || 0;
  return at < 0 ? Math.max(length + at, 0) : Math.min(at, length);
}
function spliceCount(count: number, limit: number): number {
  return Math.min(Math.max(Math.trunc(Number(count)) || 0, 0), limit);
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
function checkedValues(
  values: readonly CellValue[],
  limit: number,
  images?: Worksheet['workbook'],
): StoredCellValue[] {
  if (!Array.isArray(values) || values.length > limit)
    throw new RangeError('Table values exceed the available positions');
  // A row keeps its original length and holes. Only supplied entries
  // visit the destination, including explicit undefined, which clears it.
  return values.map((v) => {
    const value = snapshotValue(v ?? null);
    return images ? checkCellImage(value, images) : value;
  });
}
function linkTip(value: StoredCellValue | undefined): string | undefined {
  return value && typeof value === 'object' && 'hyperlink' in value ? value.tooltip : undefined;
}
function checkedFilterButton(input: boolean | undefined): boolean | undefined {
  const value = looseFlag(input);
  if (value !== undefined && typeof value !== 'boolean')
    throw new RangeError('Invalid table column');
  return value;
}
// Only the first position receives the implicit label. A write through
// either the draft or a column handle makes even "Total" explicit.
const automaticLabel = {
  enumerable: true,
  configurable: true,
  get() {
    return 'Total';
  },
  set(this: TableColumnProperties, value: string | undefined) {
    Object.defineProperty(this, 'totalsRowLabel', {
      value,
      writable: true,
      enumerable: true,
      configurable: true,
    });
  },
};
function hasAutomaticLabel(field: ColumnInput) {
  return Object.getOwnPropertyDescriptor(field, 'totalsRowLabel')?.get === automaticLabel.get;
}

function checkedColumn(
  column: TableColumnProperties,
  index: number,
  name: string,
  totalsRow = true,
): TableColumnProperties {
  const { totalsRowFunction: operation } = column;
  const totalsRowLabel = hasAutomaticLabel(column) ? undefined : column.totalsRowLabel;
  const filterButton = checkedFilterButton(column.filterButton);
  // A year or another number names a column by its text, as a header cell requires.
  const label = Number.isFinite(column.name) ? String(column.name) : column.name;
  checkText(label);
  if (!label || label.length > 255) throw new RangeError('Invalid table column');
  const result: TableColumnProperties = { name: label };
  if (filterButton !== undefined) result.filterButton = filterButton;
  const { filters, customFilters } = column;
  if (customFilters !== undefined) {
    if (filters !== undefined) throw new RangeError('Conflicting filter criteria');
    result.customFilters = copyCustomFilters(customFilters);
  }
  if (filters !== undefined) result.filters = copyFilterValues(filters);
  const { calculatedColumnFormulaIsArray: array } = column;
  const expression = formulaText(column.calculatedColumnFormula);
  const formula = expression === '' ? undefined : expression;
  if (formula !== undefined) {
    checkFormula(formula);
    result.calculatedColumnFormula = formula;
  }
  if (array !== undefined) {
    if (typeof array !== 'boolean' || formula === undefined)
      throw new RangeError('Expected a calculated column formula and a boolean array flag');
    result.calculatedColumnFormulaIsArray = array;
  }
  if (totalsRowLabel !== undefined) {
    checkText(totalsRowLabel);
    result.totalsRowLabel = totalsRowLabel;
  } else if (!index && (operation === undefined || operation === 'none'))
    Object.defineProperty(result, 'totalsRowLabel', automaticLabel);
  if (operation === 'custom') {
    // ExcelJS can retain the custom flag but drop the formula for a
    // hidden totals row. Require it before writing a visible total.
    if (column.totalsRowFormula !== undefined || totalsRow) {
      const total = formulaText(column.totalsRowFormula);
      if (!total) throw new RangeError('Custom total requires a formula');
      result.totalsRowFormula = total;
    }
  } else if (operation !== undefined && operation !== 'none') {
    if (!Object.hasOwn(functions, operation)) throw new RangeError('Unknown table total');
    const field = column.name.replace(/[\[\]'#@]/g, "'$&");
    result.totalsRowFormula = `SUBTOTAL(${functions[operation]},${name}[${field}])`;
  }
  if (operation) result.totalsRowFunction = operation;
  else if (index) result.totalsRowFunction = 'none';
  if (result.totalsRowFormula) checkFormula(result.totalsRowFormula);
  const cached = column.totalsRowResult;
  if (cached !== undefined && !Number.isNaN(cached))
    result.totalsRowResult = storeFormulaResult(cached);
  return result;
}

export interface TableModel {
  name: string;
  displayName: string;
  ref: string;
  headerRow: boolean;
  totalsRow: boolean;
  style: TableStyleProperties;
  rows: CellValue[][];
  columns: TableColumnProperties[];
  tl: { address: string; row: number; col: number; $col$row: string };
  tableRef: string;
  autoFilterRef: string;
}
// As in ExcelJS, a range places the table at its first corner.
function corner(ref: string): ReturnType<typeof parseAddress> {
  const parts = typeof ref === 'string' ? ref.split(':') : [ref];
  if (parts.length !== 2) return parseAddress(ref);
  parseAddress(parts[1]!);
  return parseAddress(parts[0]!);
}

function draft(options: TableProperties): TableModel {
  const { row, col } = corner(options.ref);
  const label = columnLabel(col);
  return {
    name: options.name,
    displayName: options.displayName ?? options.name,
    ref: options.ref,
    // ExcelJS adds no header row for a null setting.
    headerRow: options.headerRow === undefined ? true : (looseFlag(options.headerRow) ?? false),
    totalsRow: looseFlag(options.totalsRow) ?? false,
    style: editableStyle(options.style ?? {}),
    columns: options.columns.map((column) => new TableField(column)),
    // Copy the input slots, including holes. Preparation validates each cell
    // before the draft is published, without rereading caller-owned rows.
    rows: options.rows.map((row) => {
      if (!Array.isArray(row)) throw new TypeError('Expected a table row array');
      return row.slice();
    }),
    tl: { row, col, address: label + row, $col$row: '$' + label + '$' + row },
    autoFilterRef: options.ref,
    tableRef: options.ref,
  };
}
function geometry(range: Range, totalsRow: boolean) {
  const { top: row, left: col } = range;
  return {
    ref: range.tl,
    tl: { row, col, address: range.tl, $col$row: range.$t$l },
    tableRef: range.range,
    autoFilterRef: new Range(row, col, range.bottom - Number(totalsRow), range.right).range,
  };
}

interface Layout {
  // Retain field identities separately from the validated column snapshots.
  fields: readonly TableColumnProperties[];
  patches: (StylePatch | undefined)[];
  // Widths belong to the worksheet columns, so the metadata has none.
  widths: (number | undefined)[];
  metadata: TableMetadata;
  range: Range;
  rows: StoredCellValue[][];
}

// Compare validated records only. Array and object edits bypass table setters,
// and an ISO string is distinct from a Date with the same serialized text.
function sameData(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
  const leftTime = dateTime(a),
    rightTime = dateTime(b);
  if (leftTime !== undefined || rightTime !== undefined) return leftTime === rightTime;
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length) return false;
    // Array.every would miss a newly filled slot in the old layout.
    for (let i = 0; i < a.length; i++) {
      if (Object.hasOwn(a, i) !== Object.hasOwn(b, i) || !sameData(a[i], b[i])) return false;
    }
    return true;
  }
  const keys = Object.keys(a);
  return (
    keys.length === Object.keys(b).length &&
    keys.every((key) => Object.hasOwn(b, key) && sameData(Reflect.get(a, key), Reflect.get(b, key)))
  );
}

// Display names, filter buttons, calculated column metadata and table styles
// affect only the table part.
// The structural name also appears in totals formulas on the grid.
function sameGrid(previous: Layout, next: Layout): boolean {
  const {
    columns: before,
    style: _previousStyle,
    displayName: _previousLabel,
    ...oldSettings
  } = previous.metadata;
  const { columns, style: _nextStyle, displayName: _nextLabel, ...settings } = next.metadata;
  return (
    before.length === columns.length &&
    sameData(oldSettings, settings) &&
    columns.every((column, i) => {
      const patch = next.patches[i];
      if (patch ? !patch.matches(previous.patches[i]) : previous.patches[i]) return false;
      return columnKeys.every(
        (key) =>
          key === 'style' ||
          key === 'filterButton' ||
          key === 'filters' ||
          key === 'customFilters' ||
          key === 'calculatedColumnFormula' ||
          key === 'calculatedColumnFormulaIsArray' ||
          sameData(column[key], before[i]![key]),
      );
    }) &&
    sameData(previous.rows, next.rows)
  );
}

/** Reads the inserted rows of a splice before returning its publication. */
export type TableEdit = (added: readonly Row[]) => () => void;
/** Stages the order of a sort. `sources` lists the former row of every row in the range. */
export type TableSort = (
  sources: readonly number[],
  moved: (value: StoredCellValue, row: number, col: number, to: number) => StoredCellValue,
) => () => void;

export class Table {
  #draft: TableModel;
  readonly #sheet: Worksheet;
  #layout: Layout | undefined;
  #cached: Range | undefined;
  #detached = false;
  constructor(sheet: Worksheet, options: TableProperties) {
    this.#sheet = sheet;
    this.#draft = draft(options);
  }
  get table(): TableModel {
    return this.model;
  }
  set table(input: TableProperties) {
    this.model = input;
  }
  get model(): TableModel {
    return this.#draft;
  }
  set model(input: TableProperties) {
    const previous = this.#draft;
    this.#draft = draft(input);
    try {
      this.validate();
    } catch (error) {
      this.#draft = previous;
      throw error;
    }
  }
  get worksheet() {
    return this.#sheet;
  }
  /** @deprecated Legacy spelling in the Node build. */
  set displayNamename(value: string) {
    this.displayName = value;
  }
  getFormula(column: TableColumnProperties): string | null {
    if (column.totalsRowFunction === undefined) throw new RangeError('Missing totals function');
    return checkedColumn(column, 1, tableName(this.name)).totalsRowFormula ?? null;
  }
  validate(): void {
    this.#normalize(this.#prepare(false));
  }
  cacheState(): void {
    if (this.#detached) throw new Error('Detached table');
    this.#cached ??= this.#layout?.range;
  }
  store(): void {
    this.initialize(false);
  }
  load(target: Worksheet): void {
    if (target === this.#sheet) {
      this.store();
      return;
    }
    const layout = this.#prepare(false);
    target.checkTable(this, this.name, this.displayName, layout.range, true);
    this.#apply(layout, target);
  }
  get name() {
    return this.#draft.name;
  }
  set name(value: TableModel['name']) {
    if (this.#draft.displayName === this.#draft.name) this.#draft.displayName = value;
    this.#draft.name = value;
  }
  get displayName() {
    return this.#draft.displayName;
  }
  set displayName(value: TableModel['displayName']) {
    this.#draft.displayName = value;
  }
  get ref() {
    return this.#draft.ref;
  }
  set ref(value: TableModel['ref']) {
    this.#draft.ref = value;
  }
  get headerRow() {
    return this.#draft.headerRow;
  }
  set headerRow(value: TableModel['headerRow']) {
    this.#draft.headerRow = value;
  }
  get totalsRow() {
    return this.#draft.totalsRow;
  }
  set totalsRow(value: TableModel['totalsRow']) {
    this.#draft.totalsRow = value;
  }
  get style() {
    return this.#draft.style;
  }
  set style(value: TableModel['style']) {
    this.#draft.style = editableStyle(value);
  }
  get columns() {
    return this.#draft.columns;
  }
  set columns(value: TableModel['columns']) {
    this.#draft.columns = value;
  }
  get rows() {
    return this.#draft.rows;
  }
  set rows(value: TableModel['rows']) {
    this.#draft.rows = value;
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
  /** @internal The blank data row of a committed table without rows. A value
   * in it was entered on the grid, and a later load reads it as a data row. */
  get insertRow(): boolean {
    const { range, metadata, rows } = this.#layout!;
    if (rows.length || this.#releasedValues) return false;
    const row = this.#sheet.findRow(range.top + Number(metadata.headerRow));
    return !metadata.columns.some((_, i) => row?.storedCell(range.left + i)?.value != null);
  }
  // A streaming commit drops its rows. Remember that the blank row held values.
  #releasedValues = false;
  /** @internal */
  release(row: number): void {
    const { range, metadata } = this.#layout!;
    if (row === range.top + Number(metadata.headerRow)) this.#releasedValues = !this.insertRow;
  }
  get theme() {
    return this.style.theme;
  }
  set theme(value: TableStyleProperties['theme']) {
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
    return columnHandle(this, this.columns[index]!, index);
  }
  addRow<T extends readonly unknown[]>(values: DynamicArray<T>, index?: number): void;
  addRow(values: readonly CellValue[], index?: number): void;
  addRow(values: readonly CellValue[], index = this.rows.length): void {
    const at = spliceStart(index, this.rows.length);
    this.rows.splice(at, 0, checkedValues(values, this.columns.length, this.#sheet.workbook));
  }
  removeRows(index: number, count = 1): void {
    const at = spliceStart(index, this.rows.length);
    this.rows.splice(at, spliceCount(count, this.rows.length - at));
  }
  addColumn<T extends readonly unknown[]>(
    column: ColumnInput,
    values: DynamicArray<T>,
    index?: number,
  ): void;
  addColumn(column: ColumnInput, values: readonly CellValue[], index?: number): void;
  addColumn(column: ColumnInput, values: readonly CellValue[], index = this.columns.length): void {
    const at = spliceStart(index, this.columns.length);
    const data = checkedValues(values, this.rows.length, this.#sheet.workbook);
    this.columns.splice(at, 0, new TableField(column));
    // Splice clamps the index to each row's end. A missing column value
    // still inserts a blank, even when the input stops before the last row.
    this.rows.forEach((row, i) => row.splice(at, 0, data[i] ?? null));
  }
  removeColumns(index: number, count = 1): void {
    const at = spliceStart(index, this.columns.length);
    const removed = spliceCount(count, this.columns.length - at);
    if (removed === this.columns.length) throw new RangeError('A table needs at least one column');
    this.columns.splice(at, removed);
    for (const row of this.rows) row.splice(at, removed);
  }
  /** @internal */
  get metadata(): TableMetadata {
    return this.#layout!.metadata;
  }
  /** @internal Appearance is live even while layout changes await commit. */
  captureMetadata(usedNames: Set<string>, copies?: TableStyleCopies): TableMetadata {
    const { fields, metadata, patches } = this.#layout!;
    // Renames can update both names together. Keep that pair with the
    // committed formulas until the structural change reaches the grid.
    const displayName =
      this.name === metadata.name ? tableName(this.displayName) : metadata.displayName;
    registerTableNames(usedNames, metadata.name, displayName);
    // Pending splices can change indexes. Follow each surviving field by
    // identity, retaining installed formatting for a detached column.
    const live = new Set(this.columns);
    const columns = metadata.columns.map((committed, index) => {
      const field = fields[index]!;
      const present = live.has(field);
      const style = present ? field.style : patches[index]?.live;
      const filterButton = present
        ? checkedFilterButton(field.filterButton)
        : committed.filterButton;
      const { style: _style, filterButton: _button, ...rest } = committed;
      return {
        // Model consumers can edit filter lists and totals caches. Keep
        // them separate from the committed layout and its live styles.
        ...(copies ? structuredClone(rest) : rest),
        ...(style && { style: copies ? copies.column(style) : new StylePatch(style).snapshot }),
        ...(filterButton !== undefined && { filterButton }),
      };
    });
    return {
      ...metadata,
      displayName,
      columns,
      style: copies ? copies.appearance(this.style) : checkedTableStyle(this.style),
    };
  }
  /** @internal Copy only the committed rows, even during a pending resize. */
  captureModel(usedNames: Set<string>, copies: TableStyleCopies): TableProperties<CellValue> {
    return {
      ...this.captureMetadata(usedNames, copies),
      ref: this.range.tl,
      rows: cloneValues(this.#layout!.rows),
    };
  }
  /** @internal */
  get range(): Range {
    return this.#layout!.range;
  }
  /** @internal Stage the effect of a worksheet splice. Rows can enter and leave
   * the data range. Any other edit has to move or remove the whole table. */
  prepareSplice(splice: GridSplice): TableEdit | 'remove' | undefined {
    const { range, metadata } = this.#layout!;
    const { axis, start, remove, insert, onlyRow } = splice;
    const after = start + remove;
    const delta = insert - remove;
    const [first, last] = axis === 'row' ? [range.top, range.bottom] : [range.left, range.right];
    if (onlyRow !== undefined && (onlyRow < range.top || onlyRow > range.bottom)) return undefined;
    if (last < start || (!delta && first >= after)) return undefined;
    const whole = first >= start && last < after;
    if (onlyRow !== undefined || (axis === 'column' && first < after && !whole))
      throw new Error(`Cannot splice columns through table ${metadata.name}`);
    if (first >= after)
      return this.#prepareRange(axis === 'row' ? range.offset(delta, 0) : range.offset(0, delta));
    if (whole) {
      this.#checkCommitted('removing the table with a splice');
      return 'remove';
    }
    return this.#prepareRows(splice);
  }
  // An edit of the worksheet must not silently discard pending grid edits.
  #checkCommitted(action: string): void {
    if (this.#cached || !sameGrid(this.#layout!, this.#prepare(false)))
      throw new Error(`Commit pending table changes before ${action}`);
  }
  // Replaced rows stay in the table. Only the difference inserts or deletes rows.
  #prepareRows({ start, remove, insert }: GridSplice): TableEdit | undefined {
    const { range, metadata, rows } = this.#layout!;
    const { name, headerRow, totalsRow } = metadata;
    const after = start + remove;
    const edited = (row: number) => start <= row && row < after;
    if (headerRow && edited(range.top))
      throw new Error(
        `Cannot delete or replace the header row of table ${name} without the whole table`,
      );
    if (totalsRow && edited(range.bottom))
      throw new Error(
        `Cannot delete or replace the totals row of table ${name} without the whole table`,
      );
    const top = range.top + Number(headerRow);
    // A splice moves the blank row of an empty table like any data row.
    const blank = rows.length
      ? undefined
      : Array.from(
          { length: range.right - range.left + 1 },
          (_, j) => this.#sheet.findRow(top)?.storedCell(range.left + j)?.valueSnapshot ?? null,
        );
    const height = blank ? 1 : rows.length;
    const end = top + height;
    const split = start + Math.min(remove, insert);
    const lines = { start: split, remove: after - split, insert: start + insert - split };
    const [first, last] = spliceSpan(range.top, range.bottom, lines)!;
    const grown = range.top < split && split <= range.bottom ? lines.insert : 0;
    // Positions in the stored rows, after the replaced ones.
    const from = Math.max(start, top);
    const to = Math.min(Math.max(after, from), end);
    const inserted = Math.max(0, Math.min(split, end) - from) + grown;
    if (from < end && to > from && !(height - (to - from) + inserted))
      throw new Error(`Cannot delete every data row of table ${name}`);
    this.#checkCommitted('changing its rows with a splice');
    if (!Object.isExtensible(this.rows))
      throw new Error('Cannot change a table with read-only rows');
    const apply = this.#prepareRange(new Range(first, range.left, last, range.right));
    return (added) => {
      const values = Array.from({ length: inserted }, (_, i) => {
        const row = added[from - start + i]!;
        return Array.from(
          { length: range.right - range.left + 1 },
          (_, j) => row.storedCell(range.left + j)?.valueSnapshot ?? null,
        );
      });
      const publish = apply(added);
      return () => {
        if (blank) {
          this.rows.push(blank.map(readValue));
          rows.push(blank);
        }
        this.rows.splice(from - top, to - from, ...values.map((row) => row.map(readValue)));
        rows.splice(from - top, to - from, ...values);
        publish();
      };
    };
  }
  // Stage only the geometry. The worksheet moves the cells.
  #prepareRange(range: Range): TableEdit {
    const layout = this.#layout!;
    const draft = this.#draft;
    if (draft.ref !== layout.range.tl)
      throw new Error('Commit the pending table move before splicing');
    const next = geometry(range, layout.metadata.totalsRow);
    for (const key of Object.keys(next))
      if (!Object.getOwnPropertyDescriptor(draft, key)?.writable)
        throw new Error('Cannot move a table with read-only coordinates');
    const metadata = { ...layout.metadata, tableRef: next.tableRef };
    return () => () => {
      Object.assign(draft, next);
      this.#layout = { ...layout, metadata, range };
      if (this.#cached) this.#cached = range;
    };
  }
  /** @internal Check whether a sort may move rows of this table. */
  prepareSort(area: Range): TableSort | undefined {
    const { range, metadata, rows } = this.#layout!;
    if (!range.intersects(area)) return undefined;
    const { name, headerRow, totalsRow } = metadata;
    const data = new Range(
      range.top + Number(headerRow),
      range.left,
      range.bottom - Number(totalsRow),
      range.right,
    );
    // Header cells repeat the column names, and half a row would mix up its records.
    if (
      area.top < data.top ||
      area.bottom > data.bottom ||
      area.left > data.left ||
      area.right < data.right
    )
      throw new Error(
        `Cannot sort ${area.range}: of table ${name} only data rows can move, with all their columns. They are in ${data.range}`,
      );
    this.#checkCommitted(`sorting table ${name}`);
    // The blank row of an empty table stays where it is.
    if (!rows.length) return undefined;
    if (!Object.isExtensible(this.rows))
      throw new Error('Cannot change a table with read-only rows');
    return (sources, moved) => this.#stageSort(area, data.top, sources, moved);
  }
  // The worksheet sorts the cells. The stored rows and the draft follow.
  #stageSort(area: Range, top: number, ...[sources, moved]: Parameters<TableSort>): () => void {
    const { range, rows } = this.#layout!;
    const former = (i: number) => (sources[top + i - area.top] ?? top + i) - top;
    // The cells may have lost a formula group that the stored rows still have.
    const ungrouped = (stored: StoredCellValue, i: number, j: number): StoredCellValue => {
      if (!stored || typeof stored !== 'object' || !isFormulaFollower(stored)) return stored;
      const { row, col } = parseAddress(stored.sharedFormula);
      const master = rows[row - top]?.[col - range.left];
      if (!master || typeof master !== 'object' || !isFormulaMaster(master)) return stored;
      if (former(i) === i && former(row - top) === row - top) return stored;
      const formula = translateFormula(master.formula, top + i - row, range.left + j - col);
      return Object.freeze(ungroupedFormula(stored, formula));
    };
    const updates: (() => void)[] = [];
    // The caller may have used one array for several rows.
    const repeated = new Set(this.rows).size < this.rows.length;
    for (const to of rows.keys()) {
      const from = former(to);
      const changed: [number, CellValue][] = [];
      // map keeps the gaps of a short or sparse row.
      const row = rows[from]!.map((stored, j) => {
        const own = ungrouped(stored, from, j);
        const value = moved(own, top + from, range.left + j, top + to);
        if (value !== stored) changed.push([j, readValue(value)]);
        return value;
      });
      if (from === to && !changed.length) continue;
      let pending = this.rows[from]!;
      if (changed.length && (repeated || Object.isFrozen(pending))) pending = pending.slice();
      updates.push(() => {
        for (const [j, value] of changed) pending[j] = value;
        rows[to] = row;
        this.rows[to] = pending;
      });
    }
    return () => {
      for (const apply of updates) apply();
    };
  }
  /** @internal A splice can move the links of a formula group, or end the group.
   * Keep the stored rows in step, so a later commit writes the same formulas. */
  refreshFormulas(): void {
    const { range, metadata, rows } = this.#layout!;
    const top = range.top + Number(metadata.headerRow);
    for (const [i, row] of rows.entries())
      for (const [j, stored] of row.entries()) {
        if (!stored || typeof stored !== 'object') continue;
        if (!('sharedFormula' in stored) && !('ref' in stored)) continue;
        const group = this.#sheet.findRow(top + i)?.storedCell(range.left + j)?.storedFormula;
        if (!group) continue;
        const value = regroupedFormula(stored, group);
        const pending = this.rows[i];
        if (pending && sameData(pending[j], stored)) pending[j] = readValue(value);
        row[j] = value;
      }
  }
  /** @internal Stage moved references in the stored rows, the draft and the columns.
   * Grouped formulas follow the cells with `refreshFormulas`. */
  prepareReferences(move: (formula: string) => string): () => void {
    const { rows, metadata } = this.#layout!;
    const updates: (() => void)[] = [];
    const stage = (target: object, key: PropertyKey, value: unknown): void => {
      if (Object.isFrozen(target))
        throw new Error('Cannot change a table with read-only rows or columns');
      updates.push(() => Reflect.set(target, key, value));
    };
    for (const row of [...rows, ...this.rows])
      for (const [j, value] of row.entries()) {
        if (!value || typeof value !== 'object' || !isFormulaMaster(value) || value.ref) continue;
        const formula = move(value.formula);
        if (formula !== value.formula) stage(row, j, Object.freeze({ ...value, formula }));
      }
    for (const column of [...metadata.columns, ...this.columns])
      for (const key of ['calculatedColumnFormula', 'totalsRowFormula'] as const) {
        const text = column[key];
        if (typeof text !== 'string') continue;
        const formula = move(text);
        if (formula !== text) stage(column, key, formula);
      }
    return () => {
      for (const apply of updates) apply();
    };
  }
  /** @internal */
  detach(): void {
    this.#detached = true;
  }
  #prepare(importing: boolean): Layout {
    if (this.#detached) throw new Error('Detached table');
    const name = tableName(this.name),
      displayName = tableName(this.displayName);
    const { row, col } = corner(this.ref);
    const headerRow = looseFlag(this.headerRow) ?? false,
      totalsRow = looseFlag(this.totalsRow) ?? false;
    if (typeof headerRow !== 'boolean' || typeof totalsRow !== 'boolean')
      throw new TypeError('Invalid table row flag');
    if (!this.columns.length) throw new RangeError('Empty table');
    // An Excel table covers at least one data row, blank if it has no rows.
    const range = new Range(
      row,
      col,
      row + Math.max(this.rows.length, 1) + Number(headerRow) + Number(totalsRow) - 1,
      col + this.columns.length - 1,
    );
    this.#sheet.checkTable(this, name, displayName, range, importing);
    const keys = new Set<string>();
    const patches: Layout['patches'] = [];
    const widths: Layout['widths'] = [];
    const fields = Array.from(this.columns);
    const columns = fields.map((c, i) => {
      const column: ColumnInput = checkedColumn(c, i, name, totalsRow);
      const style = c.style;
      const patch = style && new StylePatch(style);
      patches.push(patch);
      widths.push(checkedWidth(c.width));
      if (patch) column.style = patch.snapshot;
      const key = column.name.toLowerCase();
      if (keys.has(key)) throw new RangeError('Duplicate table column');
      keys.add(key);
      return column;
    });
    // An imported table can precede the images of its workbook.
    const images = importing ? undefined : this.#sheet.workbook;
    const rows = Array.from(this.rows, (r) => checkedValues(r, columns.length, images));
    if (!importing) this.#checkTips(rows);
    return {
      range,
      rows,
      patches,
      widths,
      fields,
      metadata: {
        name,
        displayName,
        tableRef: range.range,
        headerRow,
        totalsRow,
        columns,
        style: checkedTableStyle(this.style, true),
      },
    };
  }
  // A committed row can hold a longer tip from a file. A new one is refused
  // before the first cell changes.
  #checkTips(rows: Layout['rows']): void {
    let held: Set<string | undefined> | undefined;
    for (const row of rows)
      for (const value of row) {
        const tip = linkTip(value);
        if (tip === undefined || tip.length <= 255) continue;
        held ??= new Set(this.#layout?.rows.flatMap((stored) => stored.map(linkTip)));
        if (!held.has(tip)) checkTooltip(tip);
      }
  }
  /** @internal Attach imported metadata without rewriting any worksheet cell. */
  initialize(importing: boolean): void {
    const layout = this.#prepare(importing);
    if (!importing) this.#apply(layout);
    this.#publish(layout);
  }
  #applyWidths({ widths, range }: Layout, target: Worksheet): void {
    widths.forEach((width, i) => {
      if (width !== undefined) target.getColumn(range.left + i).width = width;
    });
  }
  // Applied by a commit, or ignored by an import. A frozen field keeps its own.
  #dropWidths({ fields }: Layout): void {
    for (const field of fields)
      if (field.width !== undefined) Reflect.set(field, 'width', undefined);
  }
  #publish(layout: Layout): void {
    this.#normalize(layout);
    this.#dropWidths(layout);
    this.#layout = layout;
    this.#cached = undefined;
  }
  #normalize(layout: Layout): void {
    const { range, metadata } = layout;
    Object.assign(this.#draft, geometry(range, metadata.totalsRow));
    this.columns.forEach((column, index) => {
      const checked = metadata.columns[index]!;
      // Preserve the caller's editable style across validation and commits.
      // A validation without a commit keeps the pending width.
      const { style: _snapshot, width: _pending, ...fields } = new TableField(checked);
      Object.assign(column, fields);
      if (hasAutomaticLabel(checked))
        Object.defineProperty(column, 'totalsRowLabel', automaticLabel);
      if (checked.filters) column.filters = copyFilterValues(checked.filters);
      if (checked.customFilters) column.customFilters = copyCustomFilters(checked.customFilters);
      const cached = checked.totalsRowResult;
      if (isDate(cached)) column.totalsRowResult = new Date(cached);
      else if (cached !== null && typeof cached === 'object')
        column.totalsRowResult = { ...cached };
    });
    // The editable draft must not mutate the last committed layout.
    this.rows = layout.rows.map((row) => row.map(readValue));
  }
  #apply(layout: Layout, target = this.#sheet): void {
    const { range, metadata, rows, patches } = layout;
    const { columns, headerRow, totalsRow } = metadata;
    const previous = target === this.#sheet ? (this.#cached ?? this.#layout?.range) : undefined;
    if (previous) {
      // The blank row of an empty table was never written here. Whatever it
      // holds was entered on the grid and stays.
      const blank = this.#layout!.rows.length
        ? 0
        : previous.top + Number(this.#layout!.metadata.headerRow);
      // A wide table can contain many empty rows. Clear only stored cells
      // in the old rectangle and leave the overlapping region intact.
      for (let row = previous.top; row <= previous.bottom; row++) {
        if (row === blank) continue;
        if (range.contains(row, previous.left) && range.contains(row, previous.right)) continue;
        const stored = this.#sheet.findRow(row);
        if (!stored) continue;
        for (const cell of stored.allocatedCells()) {
          if (
            cell.col >= previous.left &&
            cell.col <= previous.right &&
            !range.contains(row, cell.col)
          )
            cell.value = null;
        }
      }
      // Removed data or totals must not survive as the new blank row.
      const first = range.top + Number(headerRow);
      if (!rows.length && first !== blank) {
        for (const cell of this.#sheet.findRow(first)?.allocatedCells() ?? []) {
          if (range.contains(first, cell.col) && previous.contains(first, cell.col))
            cell.value = null;
        }
      }
    }
    const write = (row: number, i: number, value: CellValue) => {
      const cell = target.getCell(row, range.left + i);
      // Editing a cell date must not mutate the committed layout.
      cell.loadValue(readValue((value ?? null) as StoredCellValue));
      const patch = patches[i];
      if (patch) cell.patchStyle(patch);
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
    this.#applyWidths(layout, target);
  }
  commit(): void {
    const next = this.#prepare(false);
    if (!this.#cached && this.#layout && sameGrid(this.#layout, next)) {
      this.#applyWidths(next, this.#sheet);
      this.#dropWidths(next);
      this.#layout = next;
      return;
    }
    this.#apply(next);
    this.#publish(next);
  }
}
