import type { EditableStyle, StyleLink, StyleValidation } from './field-editor.js';
import type { RowIterationOptions, Worksheet } from './worksheet.js';
import { checkColumn, columnLabel, MAX_COLUMNS, MAX_ROWS } from './address.js';
import { snapshotValue, assignCellValue, checkCellImage, type CellValue } from './value.js';
import { fillFollowers, hasOwnValue } from './value-rows.js';
import type { Cell } from './cell.js';
import { defaultStyle, hasStyle, sameDetails, type CellStyle } from './style.js';
import { looseNumber } from './loose.js';
import { Axis } from './axis.js';

type Header = string | readonly string[];
type Visitor = (cell: Cell, rowNumber: number) => void;
export interface ColumnDefinition {
  readonly key?: string | undefined;
  readonly header?: Header | undefined;
  readonly width?: number | undefined;
  readonly hidden?: boolean;
  readonly outlineLevel?: number;
  readonly style?: CellStyle;
  /** Only a `ColumnGroup` has children. */
  readonly children?: never;
}

// Metadata retains the caller's array. Capture cell text once per assignment
// so editing metadata never rewrites a worksheet implicitly.
// A header may be any cell value, as in ExcelJS. Validate without copying.
function checkedHeader(value: Header | undefined): {
  source: string | string[] | undefined;
  lines: CellValue[];
} {
  if (value === undefined) return { source: undefined, lines: [] };
  const list: unknown = value;
  if (Array.isArray(list) && list.length > MAX_ROWS) throw new TypeError('Invalid column header');
  const lines = (Array.isArray(list) ? Array.from(list) : [list]) as CellValue[];
  for (const line of lines) if (line !== undefined) snapshotValue(line);
  return { source: value as string | string[], lines };
}

// Numeric keys become text. A null or empty key means no key.
function checkedKey(value: unknown): string | undefined {
  if (value === undefined || value === null || value === '') return undefined;
  if (Number.isFinite(value)) return String(value);
  if (typeof value !== 'string') throw new RangeError('Invalid column key');
  return value;
}

/** @internal */
export function checkedWidth(input: unknown): number | undefined {
  const value = looseNumber(input);
  if (value !== undefined && (!Number.isFinite(value) || value < 0 || value > 255))
    throw new RangeError('Column width must be at least 0 and at most 255');
  return value;
}

// Compare live fields before XLSX normalization. Object key order is irrelevant,
// but an explicit clear and the order of gradient stops are observable.
function sameColumnStyle(left: CellStyle, right: CellStyle): boolean {
  const pending: [unknown, unknown][] = [[left, right]];
  const visited = new WeakMap<object, WeakSet<object>>();
  while (pending.length) {
    const [a, b] = pending.pop()!;
    if (a === b) continue;
    if (!a || !b || typeof a !== 'object' || typeof b !== 'object') return false;
    if (Array.isArray(a) !== Array.isArray(b)) return false;
    if (Array.isArray(a) && Array.isArray(b) && a.length !== b.length) return false;
    let matches = visited.get(a);
    if (matches?.has(b)) continue;
    if (!matches) visited.set(a, (matches = new WeakSet()));
    matches.add(b);
    const keys = Object.keys(a);
    if (keys.length !== Object.keys(b).length) return false;
    for (const key of keys) {
      if (!Object.prototype.propertyIsEnumerable.call(b, key)) return false;
      pending.push([Reflect.get(a, key), Reflect.get(b, key)]);
    }
  }
  return true;
}

interface ColumnRange {
  min: number;
  max: number;
  width: number;
  style: EditableStyle;
  isCustomWidth: boolean;
  hidden: boolean;
  outlineLevel: number;
  collapsed: boolean;
}

type ColumnRangeInput = Pick<ColumnRange, 'min' | 'max'> &
  Pick<ColumnDefinition, 'width' | 'style' | 'hidden' | 'outlineLevel'> &
  Partial<Pick<ColumnRange, 'isCustomWidth' | 'collapsed'>>;

export class Column extends Axis {
  // Optional, so that an object literal still fits Partial<Column>.
  declare readonly ['constructor']: Function &
    Partial<Pick<typeof Column, 'toModel' | 'fromModel'>>;

  // Only formatting participates in this compact representation. The full
  // worksheet model also records key and header metadata per column.
  static toModel(columns?: readonly Column[] | null): ColumnRange[] | undefined {
    if (!columns?.length) return undefined;
    const length = columns.length;
    checkColumn(length);
    const ranges: ColumnRange[] = [];
    let first: Column | undefined;
    for (let i = 0; i < length; i++) {
      const column = columns[i];
      if (!column || column.isDefault) {
        first = undefined;
        continue;
      }
      const range = ranges.at(-1);
      if (first && range && column.width === range.width && column.#sameFormatting(first)) {
        range.max = i + 1;
        continue;
      }
      first = column;
      ranges.push({
        min: i + 1,
        max: i + 1,
        width: column.width ?? 9,
        style: column.style,
        isCustomWidth: column.isCustomWidth,
        hidden: column.hidden,
        outlineLevel: column.outlineLevel,
        collapsed: column.collapsed,
      });
    }
    return ranges.length ? ranges : undefined;
  }

  static fromModel(sheet: Worksheet, ranges?: readonly ColumnRangeInput[] | null): Column[] | null {
    if (!ranges?.length) return null;
    if (ranges.length > MAX_COLUMNS) throw new RangeError('Too many column ranges');
    const ordered = ranges
      .map(({ min, max, width, hidden = false, outlineLevel = 0, style }) => {
        checkColumn(min);
        checkColumn(max);
        return { min, max, width, hidden, outlineLevel, style };
      })
      .sort((a, b) => a.min - b.min);
    let last = 0;
    for (const { min, max } of ordered) {
      if (min <= last || max < min) throw new RangeError('Invalid worksheet column range');
      last = max;
    }
    const columns: Column[] = [];
    for (const { min, max, style, ...definition } of ordered) {
      while (columns.length < min - 1) columns.push(new Column(sheet, columns.length + 1));
      // Validate a shared style once even for a range spanning the grid.
      const first = new Column(sheet, min, definition);
      if (style !== undefined) first.style = style;
      columns.push(first);
      while (columns.length < max) {
        const column = new Column(sheet, columns.length + 1, definition);
        if (style !== undefined) column.attachStyle(first.styleEditor);
        columns.push(column);
      }
    }
    return columns;
  }

  #key: string | undefined;
  #header: string | string[] | undefined;
  #width: number | undefined;
  #impliedWidth = false;
  readonly #sheet: Worksheet;
  readonly #number: number;
  get number(): number {
    return this.#number;
  }

  constructor(worksheet: Worksheet, number: number, definition?: ColumnDefinition) {
    super();
    this.#sheet = worksheet;
    this.#number = number;
    if (definition) this.#configure(definition);
  }

  #configure(definition: ColumnDefinition) {
    const { key, header } = definition;
    this.#key = checkedKey(key);
    const { source, lines } = checkedHeader(header);
    this.#header = source;
    const given = definition instanceof Column ? definition.givenWidth : definition.width;
    this.width = given ?? 9;
    this.#impliedWidth = given == null;
    this.hidden = definition.hidden ?? false;
    this.outlineLevel = definition.outlineLevel ?? 0;
    const style = definition.style;
    if (style) this.style = style;
    return lines;
  }

  /** @internal Stage header text until every column definition has passed validation.
   * The headers of the groups above the column come before its own lines. */
  static prepare(
    sheet: Worksheet,
    number: number,
    definition: ColumnDefinition | undefined,
    groups?: readonly string[],
  ) {
    const column = new Column(sheet, number);
    let lines = definition ? column.#configure(definition) : [];
    if (groups?.length) {
      // A null header is no line of its own.
      lines = [...groups, ...(definition?.header == null ? [] : lines)];
      column.#header = lines.slice() as string[];
    }
    return { column, lines };
  }

  get worksheet(): Worksheet {
    return this.#sheet;
  }
  get letter(): string {
    return columnLabel(this.number);
  }
  get key(): string | undefined {
    return this.#key;
  }
  set key(input: string | undefined) {
    const key = checkedKey(input);
    this.worksheet.changeColumnKey(this, key);
    this.#key = key;
  }
  get header(): string | string[] | undefined {
    return this.#header;
  }
  set header(value: Header | undefined) {
    const { source, lines } = checkedHeader(value);
    const { workbook } = this.worksheet;
    this.applyHeader(lines.map((line) => checkCellImage(assignCellValue(line), workbook)));
    this.#header = source;
  }
  get headers(): (string | undefined)[] {
    return Array.isArray(this.#header) ? this.#header : [this.#header];
  }
  get headerCount(): number {
    return this.headers.length;
  }
  /** @internal The lines have passed `assignCellValue`. */
  applyHeader(lines: readonly CellValue[]): void {
    lines.forEach((value, i) => {
      this.worksheet.getCell(i + 1, this.number).value = value;
    });
  }
  get width(): number | undefined {
    return this.#width;
  }
  set width(input: number | undefined) {
    this.#width = checkedWidth(input);
    this.#impliedWidth = false;
  }
  /** @internal A definition without a width reads as 9, as in ExcelJS. That
   * is no choice of the caller and must not replace the default of the sheet. */
  get givenWidth(): number | undefined {
    return this.#impliedWidth ? undefined : this.#width;
  }
  /** @internal The own width in the file. Without one the sheet default applies. */
  storedWidth(sheetDefault: number | undefined): number | undefined {
    if (sheetDefault !== undefined) return this.givenWidth;
    return this.isDefault ? undefined : (this.width ?? 9);
  }
  get collapsed(): boolean {
    return this.outlineLevel > 0 && this.outlineLevel >= this.worksheet.properties.outlineLevelCol;
  }
  get isCustomWidth(): boolean {
    return this.width !== undefined && this.width !== 9;
  }
  get isDefault(): boolean {
    if (this.isCustomWidth || this.hidden || this.outlineLevel) return false;
    return !hasStyle(this.styleSnapshot);
  }
  get defn(): ColumnDefinition {
    return { ...this.#properties(), style: this.style };
  }
  /** @internal */
  get metadataSnapshot(): Omit<ColumnDefinition, 'style'> {
    const header = this.#header;
    return {
      ...this.#properties(),
      header: Array.isArray(header) ? (checkedHeader(header).lines as string[]) : header,
      // A copy must not take the implied width for one that replaces the sheet default.
      ...(this.worksheet.properties.defaultColWidth !== undefined && { width: this.givenWidth }),
    };
  }
  /** @internal Stage metadata without replaying header cells over edited values. */
  prepareShift(source: Column | undefined, styles: StyleValidation): () => void {
    const key = source?.key;
    const header = source?.header;
    if (header !== undefined) checkedHeader(header);
    const width =
      source?.width ?? (this.worksheet.properties.defaultColWidth === undefined ? 9 : undefined);
    const implied = source?.givenWidth === undefined;
    const hidden = source?.hidden ?? false;
    const level = source?.outlineLevel ?? 0;
    const style = source?.styleForMove(styles) ?? defaultStyle;
    return () => {
      this.#key = key;
      this.#header = header;
      this.#width = width;
      this.#impliedWidth = implied;
      this.hidden = hidden;
      this.outlineLevel = level;
      this.attachStyle(style);
    };
  }
  #properties() {
    return {
      header: this.header,
      key: this.key,
      width: this.width,
      hidden: this.hidden,
      outlineLevel: this.outlineLevel,
    };
  }
  set defn(value: ColumnDefinition | null | undefined | false | 0 | '') {
    if (!value) {
      if (this.worksheet.existingColumn(this.number) !== this)
        throw new RangeError('Detached column');
      // Reset only the declaration. Worksheet bindings may have been moved
      // or deleted independently, and keyed rows still use the current map.
      this.#key = undefined;
      this.#header = undefined;
      this.#width = undefined;
      this.outlineLevel = 0;
      this.style = {};
      return;
    }
    const { column: next, lines } = Column.prepare(this.worksheet, this.number, value);
    if (lines.length) this.worksheet.checkHeaderWrite();
    this.key = next.key;
    this.width = next.width;
    this.#impliedWidth = next.#impliedWidth;
    this.hidden = next.hidden;
    this.outlineLevel = next.outlineLevel;
    // Preparation already validated the style. Keep its shared fields alive
    // when the header cells inherit them below.
    this.takeStyle(next);
    this.applyHeader(lines);
    this.#header = next.#header;
  }
  equivalentTo(other: Column): boolean {
    return this.width === other.width && this.#sameFormatting(other);
  }
  #sameFormatting(other: Column): boolean {
    if (this.hidden !== other.hidden || this.outlineLevel !== other.outlineLevel) return false;
    const left = this.styleEditor;
    const right = other.styleEditor;
    return sameDetails(left.details, right.details) && sameColumnStyle(left.view, right.view);
  }
  override toString(): string {
    const headers = this.headers;
    return JSON.stringify({
      key: this.key,
      width: this.width,
      headers: headers.length ? headers : undefined,
    });
  }
  protected visitExisting(visit: (cell: Cell | StyleLink) => void): void {
    // A later column setter overrides the row default even at a blank
    // intersection. Visit stored rows only, keeping merge-only spans sparse.
    for (const row of this.worksheet.allocatedRows())
      if (row.hasValues) visit(row.getCell(this.number));
    for (const link of this.worksheet.implicitColumnStyles(this.number)) visit(link);
  }
  eachCell(visit: Visitor): void;
  eachCell(options: RowIterationOptions, visit: Visitor): void;
  eachCell(options: Visitor | RowIterationOptions, callback?: Visitor): void {
    const visit = typeof options === 'function' ? options : callback!;
    this.worksheet.eachRow(typeof options === 'function' ? {} : options, (row, n) =>
      visit(row.getCell(this.number), n),
    );
  }
  get values(): (CellValue | undefined)[] {
    const result: (CellValue | undefined)[] = [];
    for (const row of this.worksheet.allocatedRows()) {
      const cell = row.storedCell(this.number);
      if (cell && hasOwnValue(cell)) result[cell.row] = cell.value;
    }
    for (const range of this.worksheet.mergedRanges) {
      if (this.number < range.left || this.number > range.right) continue;
      const value = this.worksheet.findCell(range.top, range.left)?.value ?? null;
      fillFollowers(result, range.top + Number(this.number === range.left), range.bottom, value);
    }
    return result;
  }
  set values(values: readonly (CellValue | undefined)[]) {
    const offset = Object.hasOwn(values, 0) ? 1 : 0;
    if (values.length > MAX_ROWS + 1 - offset) throw new RangeError('Too many rows');
    // map and forEach skip holes. An explicit undefined is a write that
    // clears the value. Validate the entire batch before allocating cells.
    const { workbook } = this.worksheet;
    const pending = values.map((value) => checkCellImage(assignCellValue(value), workbook));
    pending.forEach((value, i) => {
      this.worksheet.getCell(i + offset, this.number).value = value;
    });
  }
}
