import {
  cellModel,
  decodeStyleModel,
  captureModelStyle,
  ModelContext,
  type CaptureContext,
  type RestoreContext,
  type RowModel,
  modelAddress,
  type CellModelInput,
} from './cell-model.js';
import { rowBreak } from './page-setup.js';
import { Axis } from './axis.js';
import { defaultStyle } from './style.js';
import { StyleValidation, type StyleEditor } from './field-editor.js';
import type { Worksheet } from './worksheet.js';
import type { Range } from './range.js';
import type { FormulaEdits } from './formula-groups.js';
import { ColumnKeys, GridMap, MergeMap } from './grid-map.js';
import { checkSplice } from './splice.js';
import {
  checkRow,
  checkColumn,
  columnLabel,
  columnNumber,
  MAX_COLUMNS,
  parseAddress,
  type Address,
} from './address.js';
import { fillFollowers, hasOwnValue } from './value-rows.js';
import { ValueType } from './enums.js';
import { Cell, type CellValue } from './cell.js';
import type { DynamicArray } from './value.js';
import { looseNumber } from './loose.js';

// ExcelJS can supply sparse XML records with an omitted address after
// the first cell. Snapshots and standalone cell assignments remain explicit.
export type RowModelInput = Omit<Partial<RowModel>, 'cells'> & {
  cells?: readonly (Omit<CellModelInput, 'address'> & {
    address?: CellModelInput['address'] | null | undefined;
  })[];
};

export type RowValues =
  (CellValue | undefined)[] | Record<string, CellValue | undefined> | null | undefined;
export type RowInput = Readonly<RowValues>;

type CellVisitor = (cell: Cell, column: number) => void;

export class Row extends Axis {
  addPageBreak(left = 1, right = MAX_COLUMNS): void {
    this.worksheet.rowBreaks.push(rowBreak(this.number, left - 1, right - 1));
  }
  get collapsed(): boolean {
    return this.outlineLevel > 0 && this.outlineLevel >= this.worksheet.properties.outlineLevelRow;
  }
  #metrics() {
    let min = Infinity,
      max = 0,
      count = 0;
    for (const [n, cell] of this.#cells) {
      // Rectangle followers are counted below whether or not they have a handle.
      if (!hasOwnValue(cell)) continue;
      min = Math.min(min, n);
      max = Math.max(max, n);
      count++;
    }
    if (this.#merges?.size) {
      for (const range of this.#merges.keys()) {
        if (this.number < range.top || this.number > range.bottom) continue;
        const first = range.left + Number(this.number === range.top);
        if (first > range.right) continue;
        min = Math.min(min, first);
        max = Math.max(max, range.right);
        count += range.right - first + 1;
      }
    }
    return { min, max, count };
  }
  get dimensions(): { min: number; max: number } | null {
    const { min, max } = this.#metrics();
    return max ? { min, max } : null;
  }
  protected visitExisting(visit: (cell: Cell | StyleEditor) => void): void {
    for (const cell of this.#cells.values()) visit(cell);
    if (!this.#merges?.size || this.number < this.worksheet.firstPendingRow) return;
    for (const [range, anchor] of this.#merges) {
      if (this.number < range.top || this.number > range.bottom) continue;
      const editor = anchor.mergeStyleEditor;
      if (!editor) continue;
      // Only a missing follower still needs an implicit write. Every stored
      // cell above may have replaced its style independently.
      let col = range.left + Number(this.number === range.top);
      while (col <= range.right && this.#cells.has(col)) col++;
      if (col <= range.right) visit(editor);
    }
  }
  #height: number | undefined;
  get height(): number | undefined {
    return this.#height;
  }
  set height(input: number | undefined) {
    this.checkAttached();
    let value = looseNumber(input);
    // ExcelJS writes no height for zero.
    if (value === 0) value = undefined;
    if (value !== undefined && (!Number.isFinite(value) || value <= 0 || value > 409))
      throw new RangeError('Row height must be positive and at most 409 points');
    this.#height = value;
  }

  #cells = new GridMap<Cell>();
  #merges: ReadonlyMap<Range, Cell> | undefined;
  readonly #keys: ReadonlyMap<string, number>;

  #detached = false;
  /** @internal A write to a row that left the grid would be lost. */
  protected override checkAttached(): void {
    if (this.#detached)
      throw new Error(
        `Detached row: a splice cleared row ${this.number}. Get the row from the worksheet again`,
      );
  }
  /** @internal Keep the content for readers. Moved cells may still share their styles. */
  detach(moved: boolean): void {
    this.#detached = true;
    for (const cell of this.#cells.values()) cell.detach(moved);
  }
  /** @internal A row stays at its position. Move the staged content into it. */
  adopt(source: Row, moved: boolean): void {
    for (const cell of this.#cells.values()) cell.detach(moved);
    this.adoptDefaults(source);
    this.#height = source.#height;
    this.#cells = source.#cells;
  }

  readonly #sheet: Worksheet;
  get worksheet(): Worksheet {
    return this.#sheet;
  }
  constructor(
    worksheet: Worksheet,
    readonly number: number,
    keys: ReadonlyMap<string, number>,
    values?: RowInput,
    merges?: ReadonlyMap<Range, Cell>,
  ) {
    super();
    this.#sheet = worksheet;
    this.#keys = keys;
    this.#merges = merges;
    Object.freeze(this);
    if (values !== undefined) this.#initialize(values);
  }

  /** @internal Expose the new row to insertion callbacks before reading its cells. */
  static stage(
    worksheet: Worksheet,
    number: number,
    keys: ReadonlyMap<string, number>,
    values: RowInput,
    merges: ReadonlyMap<Range, Cell>,
    covered: (column: number) => Range | undefined,
    register: (row: Row) => void,
  ): void {
    const row = new Row(worksheet, number, keys, undefined, merges);
    register(row);
    row.#initialize(values, covered);
  }

  getCell(column: number | string): Cell {
    const col =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    return this.#cell(col, true);
  }

  /** @internal Start without inherited defaults so the reader can apply the file format. */
  importCell(col: number): Cell {
    return this.#cell(col, false);
  }

  #cell(col: number, inherit: boolean): Cell {
    checkColumn(col);
    return this.#cells.get(col) ?? this.#createCell(col, inherit, this.#mergeAnchor(col));
  }

  #mergeAnchor(col: number): Cell | undefined {
    if (this.#merges?.size)
      for (const [range, anchor] of this.#merges)
        if (range.contains(this.number, col)) return anchor;
    return undefined;
  }

  #newCell(col: number, inherit: boolean, anchor?: Cell): Cell {
    const cell = new Cell(this.worksheet, this.number, col);
    if (inherit) cell.inheritStyle(this, this.worksheet.existingColumn(col));
    if (anchor) cell.setAnchor(anchor);
    return cell;
  }

  #createCell(col: number, inherit: boolean, anchor: Cell | undefined): Cell {
    const cell = this.#newCell(col, inherit, anchor);
    if (this.#detached) cell.detach(false);
    this.#cells.set(col, cell);
    this.worksheet.observeCells(this, col);
    return cell;
  }

  getCellEx(address: Pick<Address, 'address' | 'col' | 'row'>): Cell {
    const { row, col } = parseAddress(address.address);
    if (row !== this.number || Number(address.col) !== col || Number(address.row) !== row)
      throw new RangeError('Inconsistent cell coordinates');
    return this.getCell(col);
  }

  // Only widen dynamic spreads. Concrete tuples still require valid cell values.
  splice<T extends unknown[]>(start: number, count: number, ...insert: DynamicArray<T>): void;
  splice(start: number, count: number, ...insert: (CellValue | undefined)[]): void;
  splice(start: number, count: number, ...insert: (CellValue | undefined)[]): void {
    checkSplice('column', start, count, insert.length);
    this.checkAttached();
    if (!count && !insert.length) return;
    this.worksheet.spliceRowCells(this, start, count, insert);
  }

  /** @internal Stage changes so a later invalid row cannot leave a partial column edit.
   * The areas are the merges of this row after the edit. */
  prepareSplice(
    start: number,
    count: number,
    insert: readonly (CellValue | undefined)[],
    formulas: FormulaEdits,
    areas: readonly Range[] = [],
    useColumnStyle = false,
    styles = new StyleValidation(),
  ) {
    const next = new GridMap<Cell>();
    const after = start + count;
    const delta = insert.length - count;
    for (const [col, source] of this.#cells) {
      if (col < start) {
        next.set(col, source);
        continue;
      }
      if (col < after) continue;
      const dest = col + delta;
      // A cleared tail at XFD must not prevent reversing a deletion.
      if (
        dest > MAX_COLUMNS &&
        source.type === ValueType.Null &&
        source.noteSnapshot === undefined &&
        source.styleSnapshot === defaultStyle
      )
        continue;
      checkColumn(dest);
      if (dest === col) {
        next.set(col, source);
        continue;
      }
      next.set(dest, source.relocated(this.number, dest, styles, formulas));
    }
    insert.forEach((value, index) => {
      if (value === undefined) return;
      const col = start + index;
      const area = areas.find((range) => range.left <= col && col <= range.right);
      if (area) {
        checkMergedInput(area, this.number, col, value);
        return;
      }
      const cell = new Cell(this.worksheet, this.number, col);
      cell.inheritStyle(this, useColumnStyle ? this.worksheet.existingColumn(col) : undefined);
      cell.value = value;
      next.set(col, cell);
    });
    if (delta < 0) {
      // Shrinking a row clears vacated handles. Never fill gaps between them.
      for (const col of this.#cells.keys()) {
        if (col < start + insert.length || next.has(col)) continue;
        // An unallocated follower can shift onto a formerly occupied position.
        // Keep it lazy so the blank tail never masks the new master link.
        if (areas.some((range) => range.left <= col && col <= range.right)) continue;
        next.set(col, new Cell(this.worksheet, this.number, col));
      }
    }
    return {
      cells: next as ReadonlyMap<number, Cell>,
      /** The master of a cut merge replaces a former follower. */
      place: (cell: Cell) => {
        const former = next.get(cell.col);
        if (former) cell.keepNote(former);
        next.set(cell.col, cell);
      },
      publish: () => {
        for (const [col, cell] of this.#cells)
          if (next.get(col) !== cell) cell.detach(col >= after);
        this.#cells = this.#cells.publishSplice(next);
      },
    };
  }

  /** @internal Validate live styles before the splice can change defined names. */
  duplicationStyles(): (target: Row) => void {
    const height = this.height;
    const rowStyle = this.styleEditor;
    const styles = new Map<number, StyleEditor>();
    for (const [col, cell] of this.#cells) styles.set(col, cell.styleEditor);
    if (this.#merges?.size) {
      for (const [range, anchor] of this.#merges) {
        if (range.bottom !== this.number) continue;
        for (let col = range.left; col <= range.right; col++) {
          if (styles.has(col)) continue;
          // Resolve an implicit follower without allocating it on the source row.
          const follower = new Cell(this.worksheet, this.number, col);
          follower.inheritStyle(this, this.worksheet.existingColumn(col));
          follower.setAnchor(anchor);
          styles.set(col, follower.styleEditor);
        }
      }
    }
    // A wide merge can repeat the same large fill thousands of times.
    const validation = new StyleValidation();
    validation.check(rowStyle);
    for (const editor of styles.values()) validation.check(editor);
    return (target) => {
      target.height = height;
      target.attachStyle(rowStyle);
      for (const [col, style] of styles) target.getCell(col).attachStyle(style);
    };
  }

  /** @internal */
  copyFormatting(source: Row, mode: 'populated' | 'all'): void {
    this.height = source.height;
    this.style = source.styleSnapshot;
    source.eachCell({ includeEmpty: mode === 'all' }, (cell) => {
      this.getCell(cell.col).style = cell.styleSnapshot;
    });
  }

  /** @internal */
  relocated(
    number: number,
    merges: ReadonlyMap<Range, Cell>,
    styles: StyleValidation,
    formulas: FormulaEdits,
  ): Row {
    const row = new Row(this.worksheet, number, this.#keys, undefined, merges);
    row.hidden = this.hidden;
    row.outlineLevel = this.outlineLevel;
    row.height = this.height;
    row.relocateStyle(this, styles);
    for (const [col, cell] of this.#cells)
      row.#cells.set(col, cell.relocated(number, col, styles, formulas));
    return row;
  }

  /** @internal The master of a cut merge replaces a former follower. */
  place(cell: Cell): void {
    const former = this.#cells.get(cell.col);
    if (former) {
      cell.keepNote(former);
      former.detach(false);
    }
    this.#cells.set(cell.col, cell);
  }

  /** @internal Replace the staging map with the live worksheet registry. */
  useMerges(merges: ReadonlyMap<Range, Cell>): void {
    this.#merges = merges;
  }

  /** @internal Only considers cells with allocated handles. */
  get hasAllocatedValues(): boolean {
    for (const cell of this.#cells.values()) if (cell.type !== ValueType.Null) return true;
    return false;
  }

  get hasValues(): boolean {
    return this.hasAllocatedValues || (!!this.#merges?.size && this.#metrics().count > 0);
  }

  commit(): void {
    this.worksheet.commitRow(this);
  }

  destroy(): void {
    if (this.worksheet.findRow(this.number) !== this) return;
    this.#checkReplacement();
    this.worksheet.dropRow(this);
    this.#cells.clear();
  }

  /** @internal */
  dropCell(cell: Cell): void {
    if (this.#cells.get(cell.col) !== cell) return;
    this.worksheet.clearedPositions(this)?.forget(this.number, cell.col);
    this.#cells.delete(cell.col);
  }

  #checkReplacement(): void {
    this.checkAttached();
    for (const cell of this.#cells.values())
      if (cell.isMerged) throw new Error('Unmerge cells before replacing this row');
    if (this.#merges?.size) {
      for (const range of this.#merges.keys()) {
        if (range.top <= this.number && this.number <= range.bottom)
          throw new Error('Unmerge cells before replacing this row');
      }
    }
  }

  get model(): RowModel | null {
    const context: CaptureContext = new ModelContext();
    const cleared = this.worksheet.clearedPositions(this);
    if (!this.#merges?.size && !cleared) return this.captureModel(context);

    // A standalone row has no sheet-level ranges to carry these positions.
    // Project only this row, without publishing transient cells to the grid.
    const cells = new Map(this.#cells);
    if (this.#merges)
      for (const [range, anchor] of this.#merges) {
        if (this.number < range.top || this.number > range.bottom) continue;
        for (let col = range.left; col <= range.right; col++)
          if (!cells.has(col)) cells.set(col, this.#newCell(col, true, anchor));
      }
    if (cleared)
      for (const col of cleared.columns(this.number))
        if (!cells.has(col)) cells.set(col, this.#newCell(col, true));
    return this.#model(
      context,
      [...cells.values()].sort((a, b) => a.col - b.col),
    );
  }

  /** @internal Sheet and workbook snapshots store ranges separately. */
  captureModel(context: CaptureContext): RowModel | null {
    return this.#model(context, this.allocatedCells());
  }

  #model(context: CaptureContext, allocated: Cell[]): RowModel | null {
    const style = captureModelStyle(this, context);
    if (
      !allocated.length &&
      this.height === undefined &&
      !this.hidden &&
      !this.outlineLevel &&
      !Object.keys(style).length
    )
      return null;
    return {
      cells: allocated.map((cell) => cellModel(cell, context)),
      number: this.number,
      min: allocated[0]?.col ?? 0,
      max: allocated.at(-1)?.col ?? 0,
      height: this.height,
      style,
      hidden: this.hidden,
      outlineLevel: this.outlineLevel,
      collapsed: this.collapsed,
    };
  }

  set model(input: RowModelInput | null) {
    this.applyModel(input, new ModelContext());
  }
  /** @internal Preserve links to values and styles from earlier rows in this assignment. */
  applyModel(input: RowModelInput | null, context: RestoreContext): void {
    this.#checkReplacement();
    const model = input ?? {};
    const next = new Row(this.worksheet, this.number, this.#keys);
    next.height = model.height;
    next.hidden = model.hidden ?? false;
    next.outlineLevel = model.outlineLevel ?? 0;
    // ExcelJS copies the row's own style on assignment, even when a cell shares it.
    next.style = decodeStyleModel(model.style ?? defaultStyle);
    const source = model.number ?? this.number;
    checkRow(source);
    const cells = model.cells ?? [];
    if (!Array.isArray(cells) || cells.length > MAX_COLUMNS)
      throw new RangeError('Invalid row model cells');
    let skipped: Set<number> | undefined;
    let previous = 0;
    for (const item of cells) {
      const raw = item.address;
      const implicit = raw == null || raw === '';
      if (implicit && (!previous || item.type === ValueType.Merge))
        throw new RangeError('Missing row model cell address');
      const address = implicit ? { row: source, col: previous + 1 } : modelAddress(raw);
      const { row, col } = address;
      if (implicit) checkColumn(col);
      if (row !== source || next.#cells.has(col) || skipped?.has(col))
        throw new RangeError('Inconsistent row model addresses');
      // Only the worksheet can rebuild links. Standalone assignment skips
      // followers while validating their addresses along with ordinary cells.
      if (item.type === ValueType.Merge) {
        if (!item.master) throw new RangeError('Missing merge master');
        const master = parseAddress(item.master);
        if (master.row === row && master.col === col) throw new RangeError('Invalid merge master');
        (skipped ??= new Set()).add(col);
        continue;
      }
      previous = col;
      next.getCell(col).applyModel(item, address, context);
    }
    this.style = next.styleSnapshot;
    this.height = next.height;
    this.hidden = next.hidden;
    this.outlineLevel = next.outlineLevel;
    this.worksheet.clearedPositions(this)?.forget(this.number);
    this.#cells = next.#cells;
    this.worksheet.observeCells(this, this.allocatedWidth);
  }

  set values(values: RowInput) {
    this.#checkReplacement();
    const replacement = new Row(this.worksheet, this.number, this.#keys);
    if (this.styleSnapshot !== defaultStyle) replacement.style = this.styleSnapshot;
    replacement.#initialize(values);
    this.worksheet.clearedPositions(this)?.forget(this.number);
    this.#cells = replacement.#cells;
    this.worksheet.observeCells(this, this.allocatedWidth);
  }

  /** @internal Last column position, including implicit blanks left by unmerge. */
  get allocatedWidth(): number {
    let last = this.worksheet.clearedPositions(this)?.width(this.number) ?? 0;
    for (const col of this.#cells.keys()) last = Math.max(last, col);
    return last;
  }

  get cellCount(): number {
    const last = this.allocatedWidth;
    return this.#merges?.size ? Math.max(last, this.#metrics().max) : last;
  }

  get actualCellCount(): number {
    return this.#metrics().count;
  }

  findCell(column: number): Cell | undefined {
    checkColumn(column);
    const current = this.#cells.get(column);
    if (current) return current;
    const anchor = this.#mergeAnchor(column);
    if (!anchor && !this.worksheet.clearedPositions(this)?.contains(this.number, column))
      return undefined;
    return this.#createCell(column, true, anchor);
  }

  /** @internal Bulk value reads already account for implicit followers by range. */
  storedCell(column: number): Cell | undefined {
    return this.#cells.get(column);
  }

  /** @internal In insertion order, for edits that visit every cell. */
  storedCells(): Iterable<Cell> {
    return this.#cells.values();
  }

  /** @internal Includes blank entries with formatting, without filling gaps. */
  allocatedCells(): Cell[] {
    return [...this.#cells.values()].sort((a, b) => a.col - b.col);
  }

  eachCell(visit: CellVisitor): void;
  eachCell(options: { includeEmpty?: boolean }, visit: CellVisitor): void;
  eachCell(options: { includeEmpty?: boolean } | CellVisitor, callback?: CellVisitor): void {
    const visit = typeof options === 'function' ? options : callback!;
    if (typeof options !== 'function' && options.includeEmpty) {
      const last = this.cellCount;
      for (let col = 1; col <= last; col++) visit(this.getCell(col), col);
      return;
    }
    // Replacing row.values detaches the map. Finish walking its original cells.
    const cells = this.#cells;
    const merges = this.#merges instanceof MergeMap ? this.#merges : undefined;
    const coverage = () => (cells === this.#cells ? this.#followerSpans() : []);
    for (const col of cells.positions(coverage, merges)) {
      const cell = cells.get(col) ?? this.getCell(col);
      if (cell.type !== ValueType.Null) visit(cell, col);
    }
  }

  #followerSpans() {
    const spans = [];
    if (this.#merges?.size) {
      for (const range of this.#merges.keys()) {
        if (this.number < range.top || this.number > range.bottom) continue;
        const start = range.left + Number(this.number === range.top);
        if (start <= range.right) spans.push({ start, end: range.right });
      }
      spans.sort((a, b) => a.start - b.start);
    }
    return spans;
  }

  /** @internal One-based snapshot before expanding rectangular merges. */
  ownValues(capture = false): CellValue[] {
    const values: CellValue[] = [];
    for (const [col, cell] of this.#cells)
      if (hasOwnValue(cell)) values[col] = capture ? cell.valueSnapshot : cell.value;
    return values;
  }

  get values(): CellValue[] {
    const values = this.ownValues();
    if (this.#merges?.size) {
      for (const [range, anchor] of this.#merges) {
        if (this.number < range.top || this.number > range.bottom) continue;
        fillFollowers(
          values,
          range.left + Number(this.number === range.top),
          range.right,
          anchor.value,
        );
      }
    }
    return values;
  }

  #initialize(values: RowInput, covered?: (column: number) => Range | undefined): void {
    if (values == null) return;
    const write = (col: number, value: CellValue) => {
      const area = covered?.(col);
      if (area) checkMergedInput(area, this.number, col, value);
      else this.getCell(col).value = value;
    };
    if (Array.isArray(values)) {
      // ExcelJS treats a hole at index zero as a one-based sparse array.
      const offset = Object.hasOwn(values, 0) ? 1 : 0;
      if (values.length > MAX_COLUMNS + 1 - offset) throw new RangeError('Too many columns');
      values.forEach((value: CellValue | undefined, index: number) => {
        if (value !== undefined) write(index + offset, value);
      });
      return;
    }
    const record = values as Readonly<Record<string, CellValue | undefined>>;
    for (const key of ColumnKeys.ordered(this.#keys)) {
      if (!Object.hasOwn(record, key)) continue;
      const col = this.#keys.get(key);
      const value = record[key];
      if (value === undefined) continue;
      if (col === undefined) throw new RangeError('Column key removed during row assignment');
      write(col, value);
    }
  }
}

// A merge that grows around inserted cells shows only its master. Never drop
// a supplied value. A blank needs no cell of its own.
function checkMergedInput(area: Range, row: number, col: number, value: CellValue): void {
  if (value != null)
    throw new Error(
      `Cannot insert a value at ${columnLabel(col)}${row} into merged cells ${area.range}`,
    );
}
