import { StyleValidation, type Editable } from './field-editor.js';
import { readOnlyView } from './collection-view.js';
import { copyColor } from './style.js';
import { adapt } from '../promise.js';
import {
  worksheetModel,
  applyWorksheetModel,
  checkTableNames,
  checkWorksheetId,
  cloneableModel,
  withOwnPictures,
  worksheetAssignment,
  type WorksheetModel,
  type WorksheetModelAssignment,
} from './worksheet-model.js';
import { Range as Dimensions, mergeRange } from './dimensions.js';
import { defaultCellLimit } from './limits.js';
import { assignedSheetName, sheetNameOrDefault } from './sheet-name.js';
import type { PreservedContent } from './preserved.js';
import {
  loadedPivotTables,
  newPivotTable,
  stagePivotTable,
  type NewPivotTable,
  type PivotTable,
  type PivotTableOptions,
} from './pivot-table.js';
import {
  isPlacement,
  placement,
  type ImageRange,
  type ImagePosition,
  type ImagePlacement,
} from './image.js';
import type { ChartOptions } from './chart-options.js';
import {
  isChart,
  loadedCharts,
  newChart,
  stageChart,
  type AddedChart,
  type Chart,
  type ChartPosition,
} from './chart.js';
import type { ShapeOptions } from './shape-options.js';
import {
  isShape,
  loadedShapes,
  newShape,
  type AddedShape,
  type Shape,
  type ShapePosition,
} from './shape.js';
import { Table, type TableEdit, type TableProperties } from './table.js';
import {
  protectSheet,
  checkedProtection,
  protectionSettings,
  requestedSpins,
  ProtectionState,
  type WorksheetProtection,
  type SheetProtection,
} from './protection.js';
import {
  captureConditionalFormatting,
  conditionalGroup,
  moveConditionalFormatting,
  type ConditionalFormattingOptions,
} from './conditional-formatting.js';
import { checkSplice, type GridSplice } from './splice.js';
import { MergeEdits } from './merge-splice.js';
import { moveDrawings } from './drawing-moves.js';
import { KeptMoves } from './kept-moves.js';
import { CoveredGroups, FormulaEdits, sharedFollower, ungroupedFormula } from './formula-groups.js';
import { ClearedCells } from './cleared-cells.js';
import { DataValidations } from './validation.js';
import { checkedIgnoredError, moveIgnoredErrors, type IgnoredError } from './ignored-errors.js';
import {
  importedBreak,
  movePrintRanges,
  moveRowBreaks,
  pageSetup,
  type PageSetup,
  type RowBreak,
} from './page-setup.js';
import type { HeaderFooter } from './header-footer.js';
import {
  filterCriteria,
  filterRange,
  moveFilter,
  moveFilterCriteria,
  restoreFilterCriteria,
  type AutoFilter,
} from './filter.js';
import { prepareSheetProperties, sheetProperties, type WorksheetProperties } from './properties.js';
import type { WorkbookBase } from '../workbook.js';
import { normalizeViews, type WorksheetView } from './views.js';
import {
  assignCellValue,
  checkCellImage,
  isFormulaFollower,
  isFormulaMaster,
  formulaText,
  offsetFormulaGroup,
  type CellValue,
  type DynamicArray,
  type FormulaResult,
} from './value.js';
import { ColumnKeys, GridMap, MergeMap } from './grid-map.js';
import { valueRows } from './value-rows.js';
import { ValueType } from './enums.js';
import {
  firstFollower,
  followerCoverage,
  Range,
  type RangeArguments,
  type Location,
} from './range.js';
import {
  checkColumn,
  checkRow,
  columnNumber,
  decimalIndex,
  MAX_COLUMNS,
  MAX_ROWS,
  parseAddress,
  rowNumber,
} from './address.js';
import { Cell } from './cell.js';
import { Column, type ColumnDefinition } from './column.js';
import {
  checkHeaderSize,
  columnLayout,
  type ColumnGroup,
  type ColumnLayout,
} from './column-groups.js';
import { prepareColumnSplice } from './column-splice.js';
import { Row, type RowValues, type RowInput } from './row.js';
import { sortRequest, stageRowSort, type RowSortKey, type RowSortOptions } from './row-sort.js';
import { translateFormula } from './translate.js';
import { ReferenceMoves } from './reference-moves.js';

export type WorksheetState = 'visible' | 'hidden' | 'veryHidden';
function checkState(state: WorksheetState): void {
  if (!['visible', 'hidden', 'veryHidden'].includes(state))
    throw new RangeError('Invalid worksheet state');
}

export interface RowIterationOptions {
  includeEmpty?: boolean;
  /** Maximum merged followers on all remaining rows. Defaults to 5 million. */
  maxMergedCells?: number;
}

// A named interface needs no index signature. Defer only an index of
// unknown values to runtime. Explicit properties still need cell types.
type KeyedFields<T> = {
  [K in keyof T]: [string, unknown] extends [K, T[K]] ? unknown : CellValue;
};
type KeyedRow<T> = keyof T extends never ? never : T extends KeyedFields<T> ? T : never;

type ImportedRow<T> = T extends RowInput
  ? T
  : T extends readonly unknown[]
    ? DynamicArray<T>
    : T extends object
      ? KeyedRow<T>
      : never;

// Map each member separately so a mixed batch retains the known cell types.
type ImportedRows<T extends readonly unknown[]> = unknown[] extends T
  ? T
  : { [K in keyof T]: ImportedRow<T[K]> };

type ConditionalGroup = Editable<ConditionalFormattingOptions>;
type RowVisitor = (row: Row, number: number) => void;
type SheetImage = ImagePlacement | { readonly type: 'background'; readonly imageId: number };

// ExcelJS tests only style[0], so a callback index, as in
// rows.forEach(sheet.addRow, sheet), copies no formatting.
function insertionStyle(style: unknown): string {
  return typeof style === 'string' ? style : 'n';
}

type MoveFormula = (formula: string) => string;
const nestedEdit = () =>
  new Error('Cannot insert or delete rows or columns while a row edit reads its values');
// The cells of another sheet stay in place. Only their references move.
const unmoved: GridSplice = { axis: 'row', start: MAX_ROWS + 1, remove: 0, insert: 0 };

export class Worksheet<Owner extends WorkbookBase = WorkbookBase> {
  #committedThrough = 0;
  #activeFills = 0;
  #prepareRowView: (() => void) | undefined;
  #closed = false;
  // Why a streaming export stopped. Its producer sees this instead of a closed sheet.
  #closeReason: Error | undefined;
  /** @internal The next write must exclude all previously released positions. */
  get firstPendingRow(): number {
    return this.#committedThrough + 1;
  }
  /** @internal */
  releaseThrough(number: number): void {
    // Only a reader can come to a row that is already released.
    if (number > this.#committedThrough) {
      this.#keepSize(number);
      for (const table of this.#tableList) table.release(number);
      this.#committedThrough = number;
    }
    this.#rows.delete(number);
  }
  /** @internal A reader replaces a repeated row, also after releasing the first record. */
  replaceRow(number: number): Row {
    checkRow(number);
    return this.#createRow(number);
  }
  /** @internal A reader found another data section. */
  discardRows(): void {
    this.#rows = new GridMap<Row>();
    this.#lastRow = this.#seenThrough = 0;
  }
  // Pictures are placed by row sizes. Runs of equal rows stay small.
  readonly #sizes: { from: number; to: number; height: number | undefined; hidden: boolean }[] = [];
  #keepSize(number: number): void {
    const row = this.findRow(number);
    if (!row || (row.height === undefined && !row.hidden)) return;
    const { height, hidden } = row;
    const last = this.#sizes.at(-1);
    if (last?.to === number - 1 && last.height === height && last.hidden === hidden)
      last.to = number;
    else this.#sizes.push({ from: number, to: number, height, hidden });
  }
  /** @internal A row's height and visibility, also after a streaming commit. */
  rowSize(number: number): { height?: number | undefined; hidden: boolean } | undefined {
    if (number <= this.#committedThrough) {
      let low = 0;
      let high = this.#sizes.length;
      while (low < high) {
        const middle = (low + high) >> 1;
        if (this.#sizes[middle]!.to < number) low = middle + 1;
        else high = middle;
      }
      const run = this.#sizes[low];
      return run && run.from <= number ? run : undefined;
    }
    return this.findRow(number);
  }
  readonly #releasedArrays: Range[] = [];
  /** @internal The array formula of a released row also covers later rows. */
  keepArray(range: Range): void {
    this.#releasedArrays.push(range);
  }
  /** @internal */
  closeRows(reason?: Error): void {
    this.#closed = true;
    this.#closeReason = reason;
  }
  #checkOpen(number: number): void {
    if (this.#closeReason) throw this.#closeReason;
    if (number <= this.#committedThrough)
      throw new Error('Out of bounds: this row has been committed');
    if (this.#closed) throw new Error('Worksheet already committed');
  }
  #commitHandler: ((row?: Row) => void) | undefined;
  /** @internal Buffered sheets keep every row. Streaming adapters own the commit boundary. */
  onCommit(handler: (row?: Row) => void): void {
    this.#commitHandler = handler;
  }
  /** @internal */
  commitRow(row: Row): void {
    if (this.#commitHandler && row.number <= this.#committedThrough) return;
    if (this.findRow(row.number) !== row) throw new Error('Detached row');
    if (this.#commitHandler && this.#prepareRowView)
      throw new Error('Cannot commit while reading inserted rows');
    if (this.#commitHandler && this.#activeFills)
      throw new Error('Cannot commit during a formula fill');
    this.#commitHandler?.(row);
  }
  commit(): void {
    if (this.#commitHandler && this.#prepareRowView)
      throw new Error('Cannot commit while reading inserted rows');
    if (this.#commitHandler && this.#activeFills)
      throw new Error('Cannot commit during a formula fill');
    this.#commitHandler?.();
  }
  /** @internal */
  dropRow(row: Row): void {
    if (this.#rows.get(row.number) !== row) return;
    this.#cleared.forget(row.number);
    this.#rows.delete(row.number);
    if (row.number === this.#lastRow) this.#recountRows();
  }
  #recountRows(): void {
    this.#lastRow = Math.max(this.#committedThrough, this.#cleared.lastRow);
    for (const n of this.#rows.keys()) this.#lastRow = Math.max(this.#lastRow, n);
    for (const range of this.#merges.keys()) this.#lastRow = Math.max(this.#lastRow, range.bottom);
  }
  // Pictures, new charts and new shapes, from the lowest to the highest.
  readonly #media: (SheetImage | AddedChart | AddedShape)[] = [];
  addImage(imageId: number, range: string | ImageRange | ImagePosition): void {
    this.#media.push(placement(this, this.workbook.checkImage(imageId), range));
  }
  getImages(): ImagePlacement[] {
    return this.#media.filter((entry) => entry.type === 'image');
  }
  /** Remove a picture returned by getImages. Its registered image stays in the workbook. */
  removeImage(picture: ImagePlacement): boolean {
    if (!isPlacement(picture)) throw new TypeError('Expected a picture placement');
    const index = this.#media.indexOf(picture);
    if (index >= 0) this.#media.splice(index, 1);
    return index >= 0;
  }
  addBackgroundImage(input: number): void {
    const imageId = this.workbook.checkImage(input);
    this.#media.push(Object.freeze({ type: 'background', imageId }));
  }
  getBackgroundImageId(): number | undefined {
    return this.#media.find((entry) => entry.type === 'background')?.imageId;
  }
  /** @internal XLSX has one background. ExcelJS writes the last assignment. */
  backgroundForExport(): number | undefined {
    return this.#media.findLast((entry) => entry.type === 'background')?.imageId;
  }
  /** @internal Preserve interleaved drawing and background records in model snapshots. */
  mediaEntries() {
    return this.#media.filter((entry): entry is SheetImage => !('loaded' in entry));
  }
  /** Add a chart over a range such as `'D2:K20'`. It takes the same positions as a picture. */
  addChart(options: ChartOptions, range: string | ChartPosition): AddedChart {
    const chart = newChart(this, options, range);
    this.#media.push(chart);
    return chart;
  }
  /** The loaded and the added charts, from the lowest to the highest. */
  getCharts(): Chart[] {
    return [
      ...this.#loadedCharts.list(this.#preserved),
      ...this.addedObjects().flatMap(([object]) => (isShape(object) ? [] : [object])),
    ];
  }
  /** Remove a chart returned by getCharts. */
  removeChart(chart: Chart): boolean {
    if (!isChart(chart)) throw new TypeError('Expected a chart');
    if (chart.loaded) {
      const content = this.#preserved;
      this.#preserved = this.#loadedCharts.without(content, chart);
      return this.#preserved !== content;
    }
    const index = this.#media.indexOf(chart);
    if (index >= 0) this.#media.splice(index, 1);
    return index >= 0;
  }
  /** @internal Everything on the sheet that has a range. */
  drawnObjects() {
    return this.#media.filter((entry) => entry.type !== 'background');
  }
  /** Add a shape or text box over a range such as `'B2:D5'`. */
  addShape(options: ShapeOptions, range: string | ShapePosition): AddedShape {
    const shape = newShape(this, options, range);
    this.#media.push(shape);
    return shape;
  }
  /** The loaded and the added shapes, from the lowest to the highest. */
  getShapes(): Shape[] {
    return [
      ...this.#loadedShapes.list(this.#preserved),
      ...this.addedObjects().flatMap(([object]) => (isShape(object) ? [object] : [])),
    ];
  }
  /** Remove a shape returned by getShapes. */
  removeShape(shape: Shape): boolean {
    if (!isShape(shape)) throw new TypeError('Expected a shape');
    if (shape.loaded) {
      const content = this.#preserved;
      this.#preserved = this.#loadedShapes.without(content, shape);
      return this.#preserved !== content;
    }
    const index = this.#media.indexOf(shape);
    if (index >= 0) this.#media.splice(index, 1);
    return index >= 0;
  }
  /** @internal Each new chart and shape with the number of pictures below it. */
  addedObjects(): [object: AddedChart | AddedShape, below: number][] {
    let below = 0;
    return this.#media.flatMap((entry): [AddedChart | AddedShape, number][] => {
      if ('loaded' in entry) return [[entry, below]];
      if (entry.type === 'image') below++;
      return [];
    });
  }
  /** @internal Place a chart of a model above this many pictures. */
  loadChart(chart: AddedChart, below: number): void {
    const above = this.getImages()[below];
    this.#media.splice(above ? this.#media.indexOf(above) : this.#media.length, 0, chart);
  }
  /** @internal Place a shape of a model above this many pictures and new charts. */
  loadShape(shape: AddedShape, pictures: number, charts: number): void {
    let picture = 0;
    let chart = 0;
    const above = this.#media.findIndex((entry) => {
      if (isShape(entry)) return false;
      if ('loaded' in entry) return chart++ >= charts;
      return entry.type === 'image' && picture++ >= pictures;
    });
    this.#media.splice(above < 0 ? this.#media.length : above, 0, shape);
  }
  readonly #loadedCharts = loadedCharts(this);
  readonly #loadedShapes = loadedShapes(this);
  #preserved: PreservedContent | undefined;
  /** @internal Charts and other content of a loaded file that has no model of its own. */
  get preserved(): PreservedContent | undefined {
    const charts = this.#loadedCharts.placed(this.#preserved);
    return (this.#preserved = this.#loadedShapes.placed(charts));
  }
  /** @internal Only after validating the referenced workbook images. */
  loadPreserved(content: PreservedContent | undefined): void {
    this.#preserved = content;
  }
  /** @internal The same content after an edit, with the drawings in the same order. */
  movePreserved(content: PreservedContent): void {
    this.#loadedCharts.follow(this.#preserved, content);
    this.#loadedShapes.follow(this.#preserved, content);
    this.#preserved = content;
  }
  #pivotTables: NewPivotTable[] = [];
  /** Add a pivot table. The application calculates it when it opens the file. */
  addPivotTable(options: PivotTableOptions): NewPivotTable {
    const pivot = newPivotTable(this, options, this.#pivotTables);
    this.#pivotTables.push(pivot);
    return pivot;
  }
  /** The pivot tables of a loaded file, and those that were added. */
  getPivotTables(): PivotTable[] {
    return [...loadedPivotTables(this.#preserved).map(([pivot]) => pivot), ...this.#pivotTables];
  }
  /** Remove a pivot table returned by getPivotTables. The cells of a loaded one stay. */
  removePivotTable(pivot: PivotTable): boolean {
    if (!pivot || typeof pivot !== 'object' || !('source' in pivot || pivot.loaded))
      throw new TypeError('Expected a pivot table of getPivotTables');
    const index = this.#pivotTables.indexOf(pivot as NewPivotTable);
    if (index >= 0) return !!this.#pivotTables.splice(index, 1);
    const part = loadedPivotTables(this.#preserved).find(([other]) => other === pivot)?.[1];
    if (!part) return false;
    const pivotTables = this.#preserved!.pivotTables!.filter((other) => other !== part);
    this.#preserved = { ...this.#preserved, pivotTables };
    return true;
  }
  /** @internal */
  get newPivotTables(): readonly NewPivotTable[] {
    return this.#pivotTables;
  }
  /** Only for checked ones. */
  loadPivotTables(pivots: readonly NewPivotTable[]): void {
    this.#pivotTables = [...pivots];
  }
  /** @internal Only after validating the referenced workbook images. */
  loadImages(entries: readonly SheetImage[], background?: number): void {
    for (const entry of entries) this.#media.push(entry);
    if (background !== undefined)
      this.#media.push(Object.freeze({ type: 'background', imageId: background }));
  }

  // Lookup keys are fixed at registration. A later rename affects the
  // serialized table, and a reload registers it under the new name.
  readonly #tables: Record<string, Table> = Object.create(null);
  // Listing the record takes far longer than copying an array.
  #tableList: Table[] = [];
  #register(table: Table): void {
    this.#tables[table.metadata.name] = table;
    this.#tableList.push(table);
  }
  #registry: Readonly<Record<string, Table>> | undefined;
  get tables(): Readonly<Record<string, Table>> {
    return (this.#registry ??= readOnlyView(this.#tables));
  }
  /** Replace the tables with these definitions, as `model` does. Cells stay as they are.
   * A table of another sheet is copied. Table names must be unique when the file is saved. */
  set tables(value: Readonly<Record<string, Table>>) {
    if (value === this.#registry) return;
    const next = new Set(Object.values(value ?? {}));
    const previous = Object.entries(this.#tables),
      listed = this.#tableList;
    const clear = () => {
      for (const key of Object.keys(this.#tables)) delete this.#tables[key];
      this.#tableList = [];
    };
    clear();
    try {
      for (const table of next)
        if (listed.includes(table)) {
          // A table of another sheet listed before this one can overlap it.
          const { name, displayName } = table.metadata;
          this.checkTable(table, name, displayName, table.range, true);
          this.#register(table);
        } else this.importTable(table.model);
    } catch (error) {
      clear();
      for (const [key, table] of previous) this.#tables[key] = table;
      this.#tableList = listed;
      throw error;
    }
    for (const table of listed) if (!this.#tableList.includes(table)) table.detach();
  }
  addTable<T extends readonly (readonly unknown[])[]>(
    options: TableProperties & { rows: DynamicArray<T, unknown[]> },
  ): Table;
  addTable(options: TableProperties<CellValue>): Table;
  addTable(options: TableProperties): Table {
    const table = new Table(this, options);
    table.initialize(false);
    this.#register(table);
    return table;
  }
  /** @internal */
  importTable(options: TableProperties): void {
    const table = new Table(this, options);
    table.initialize(true);
    this.#register(table);
  }
  /** @internal */
  checkTable(
    current: Table,
    name: string,
    displayName: string,
    range: Range,
    importing: boolean,
  ): void {
    this.#prepareRowView?.();
    if (this.#merges.find(range).length) throw new RangeError('Table overlaps merged cells');
    const registered = this.#tables[name];
    if (registered && registered !== current) throw new RangeError('Duplicate table name');
    for (const other of this.getTables())
      if (other !== current && other.range.intersects(range))
        throw new RangeError('Overlapping tables');
    const keys = [name.toLowerCase(), displayName.toLowerCase()];
    for (const sheet of importing ? [this] : this.workbook.registeredWorksheets) {
      for (const other of sheet.getTables())
        if (
          other !== current &&
          (keys.includes(other.metadata.name.toLowerCase()) ||
            keys.includes(other.metadata.displayName.toLowerCase()))
        )
          throw new RangeError('Duplicate table name');
    }
  }
  getTable(name: string): Table | undefined {
    return this.#tables[name];
  }
  getTables(): Table[] {
    return [...this.#tableList];
  }
  removeTable(name: string): void {
    const table = this.getTable(name);
    if (table) {
      table.detach();
      delete this.#tables[name];
      this.#tableList = this.#tableList.filter((other) => other !== table);
    }
  }

  readonly #protection = new ProtectionState<SheetProtection>();
  get sheetProtection(): SheetProtection | null {
    return this.#protection.value;
  }
  /** Copy a protection record, such as another sheet's. null or undefined removes it. */
  set sheetProtection(value: SheetProtection | null | undefined) {
    this.#protection.value = value ? checkedProtection(value) : null;
  }
  /** Restrict editing. Without a password anyone can remove the restriction. */
  protect(password?: string, options: Partial<WorksheetProtection> = {}): Promise<void> {
    return adapt(this.#protect(password, options));
  }
  async #protect(input: unknown, options: Partial<WorksheetProtection>): Promise<void> {
    // As in ExcelJS, a sheet may be protected without a password.
    const password = input ?? '';
    // A rejected request must not cancel a valid operation already in progress.
    if (typeof password !== 'string') throw new TypeError('Expected a worksheet password');
    const settings = protectionSettings(options, requestedSpins);
    await this.#protection.request((current) => protectSheet(password, settings, current));
  }
  /** @internal The newest password hash while it is still being computed. */
  holdProtection(): Promise<SheetProtection | null> | undefined {
    return this.#protection.hold();
  }
  unprotect(): void {
    this.#protection.value = null;
  }
  /** @internal Prevalidated metadata from an imported worksheet. */
  loadProtection(value: SheetProtection): void {
    this.#protection.value = value;
  }

  #conditional: ConditionalGroup[] = [];
  get conditionalFormattings(): ConditionalGroup[] {
    return this.#conditional;
  }
  set conditionalFormattings(groups: readonly ConditionalFormattingOptions[]) {
    if (!Array.isArray(groups)) throw new TypeError('Expected conditional formatting groups');
    for (const group of groups) conditionalGroup(group);
    this.#conditional = groups as ConditionalGroup[];
  }
  /** @internal Capture the document footer or committed streaming sheet. */
  commitConditionalFormatting() {
    return captureConditionalFormatting(this.#conditional);
  }
  addConditionalFormatting(options: ConditionalFormattingOptions): void {
    conditionalGroup(options);
    this.#conditional.push(options as ConditionalGroup);
  }
  /** A predicate keeps matching groups. A null or omitted filter clears the list. */
  removeConditionalFormatting(
    filter?:
      | number
      | null
      | ((group: ConditionalGroup, index: number, groups: ConditionalGroup[]) => unknown),
  ): void {
    if (typeof filter === 'number') this.#conditional.splice(filter, 1);
    else this.#conditional = typeof filter === 'function' ? this.#conditional.filter(filter) : [];
  }
  #validations = new DataValidations();
  #properties: WorksheetProperties;
  #breaks: RowBreak[] = [];
  get dataValidations() {
    return this.#validations;
  }
  /** The rules of another sheet are shared with it, as in ExcelJS. */
  set dataValidations(value: DataValidations) {
    if (value instanceof DataValidations) this.#validations = value;
    else {
      const next = new DataValidations();
      next.model = (value as DataValidations).model;
      this.#validations = next;
    }
  }
  /** @deprecated Use properties.tabColor. */
  get tabColor() {
    return this.#properties.tabColor;
  }
  set tabColor(value: WorksheetProperties['tabColor']) {
    if (value === undefined || value === null) delete this.#properties.tabColor;
    else {
      copyColor(value);
      this.#properties.tabColor = value;
    }
  }
  get properties() {
    return this.#properties;
  }
  set properties(value: WorksheetProperties) {
    this.#properties = value ?? prepareSheetProperties().live;
  }
  /** @internal */
  get propertiesForExport(): WorksheetProperties {
    return sheetProperties(this.#properties);
  }
  get rowBreaks() {
    return this.#breaks;
  }
  set rowBreaks(value: RowBreak[]) {
    this.#breaks = Array.from(value ?? [], importedBreak);
  }
  #ignoredErrors: IgnoredError[] = [];
  /** Where a spreadsheet application hides its green error marks. */
  get ignoredErrors(): IgnoredError[] {
    return this.#ignoredErrors;
  }
  /** Copies the records, such as another sheet's. null or undefined removes them. */
  set ignoredErrors(value: readonly IgnoredError[] | null | undefined) {
    if (value != null && !Array.isArray(value))
      throw new TypeError('Expected a list of ignored errors');
    this.#ignoredErrors = Array.from(value ?? [], checkedIgnoredError);
  }
  #page: Partial<PageSetup> = pageSetup();
  get pageSetup(): Partial<PageSetup> {
    return this.#page;
  }
  set pageSetup(settings: Partial<PageSetup>) {
    this.#page = settings ?? {};
  }
  #headerFooter: HeaderFooter = {
    differentFirst: false,
    differentOddEven: false,
    oddHeader: null,
    oddFooter: null,
    evenHeader: null,
    evenFooter: null,
    firstHeader: null,
    firstFooter: null,
  };
  get headerFooter(): HeaderFooter {
    return this.#headerFooter;
  }
  set headerFooter(value: HeaderFooter) {
    this.#headerFooter = value ?? {};
  }

  #filter: AutoFilter | undefined;
  get autoFilter(): AutoFilter | undefined {
    return this.#filter;
  }
  set autoFilter(value: AutoFilter | undefined) {
    // Object endpoints remain editable. The XLSX writer validates them again.
    // ExcelJS writes no filter for null or an empty string.
    const input = (value as unknown) === null || (value as unknown) === '' ? undefined : value;
    const range = input === undefined ? undefined : filterRange(input);
    this.#filter = typeof input === 'string' ? range : input;
    restoreFilterCriteria(this, undefined);
  }

  #merges = new MergeMap();
  #cleared = new ClearedCells();
  #rows = new GridMap<Row>();
  readonly #keys = new ColumnKeys();
  #columns: Column[] = [];
  // A cell can expose the column list without creating all preceding columns.
  #seenThrough = 0;
  #definedThrough = 0;
  #columnView: readonly Column[] | undefined;
  #lastRow = 0;
  #appendThrough = 0;
  #views: WorksheetView[] = [];

  get views(): WorksheetView[] {
    return this.#views;
  }
  set views(views: readonly WorksheetView[]) {
    // ExcelJS writes no views for null or undefined.
    this.replaceViews(views ?? []);
  }
  /** @internal Keep live handles only after checking the entire replacement. */
  replaceViews(views: readonly WorksheetView[]): readonly WorksheetView[] {
    const snapshot = normalizeViews(views);
    this.#views = views as WorksheetView[];
    return snapshot;
  }
  /** @internal */
  get viewsForExport(): readonly WorksheetView[] {
    return normalizeViews(this.#views);
  }

  #orderNo = 0;
  /** Sort key for workbook tabs. The worksheet ID remains stable when this changes. */
  get orderNo(): number {
    return this.#orderNo;
  }
  set orderNo(value: number) {
    if (!Number.isFinite(value) || Math.abs(value) > Number.MAX_SAFE_INTEGER)
      throw new RangeError('Invalid worksheet order');
    this.#orderNo = value;
  }

  #id: number;
  get id(): number {
    return this.#id;
  }
  /** Names the sheet's XML parts. It must be free in the workbook. */
  set id(value: number) {
    if (value === this.#id) return;
    checkWorksheetId(value);
    this.workbook.renumberWorksheet(this, value);
    this.#id = value;
  }
  #name: string;
  #state: WorksheetState = 'visible';
  readonly #book: Owner;

  constructor(
    workbook: Owner,
    id: number,
    name: string,
    properties?: Partial<WorksheetProperties>,
  ) {
    this.#properties = prepareSheetProperties(properties ?? undefined).live;
    this.#book = workbook;
    this.#id = id;
    // Each caller checks the name. A streamed sheet keeps the name in its file.
    this.#name = name;
  }

  get model(): WorksheetModel {
    return worksheetModel(this);
  }
  set model(input: WorksheetModelAssignment) {
    const source = structuredClone(withOwnPictures(cloneableModel(input), this.workbook));
    if (source.id !== undefined) checkWorksheetId(source.id);
    if (source.state !== undefined) checkState(source.state);
    const model = worksheetAssignment(source, {
      id: this.id,
      name: this.#checkedName(source.name),
      state: this.state,
    });
    const others = this.workbook.registeredWorksheets.filter((sheet) => sheet !== this);
    const draft = new Worksheet(this.workbook, this.id, model.name);
    const checkImage = (id: number) => this.workbook.checkImage(id);
    const targets = new Map(others.map((peer) => [peer.id, peer]));
    applyWorksheetModel(draft, model, checkImage, targets.set(this.id, draft));
    checkTableNames([...others, draft]);
    // Replay the validated plain data to bind child handles and shared tab colors to this worksheet.
    this.#name = draft.name;
    this.#validations = new DataValidations();
    this.#breaks = [];
    this.#media.length = 0;
    this.removeConditionalFormatting();
    this.unprotect();
    for (const name of Object.keys(this.#tables)) this.removeTable(name);
    // Existing sparse walks keep the old rows and their lazy merge anchors.
    this.#merges = new MergeMap();
    this.#cleared = new ClearedCells();
    this.#rows = new GridMap<Row>();
    this.#lastRow = 0;
    this.#appendThrough = 0;
    this.#prepareRowView = undefined;
    applyWorksheetModel(this, model, checkImage, targets.set(this.id, this));
  }
  get workbook(): Owner {
    return this.#book;
  }
  get name(): string {
    return this.#name;
  }
  set name(name: string | undefined) {
    this.#name = this.#checkedName(name);
  }
  #checkedName(name: string | undefined): string {
    const input = sheetNameOrDefault(name, this.id);
    if (input === this.#name) return input;
    const next = assignedSheetName(input);
    if (next === this.#name) return next;
    const key = next.toLowerCase();
    // Document sheets include their own name in the duplicate check.
    // A streaming sheet may change casing, but cannot shadow another tab.
    for (const sheet of this.workbook.registeredWorksheets) {
      if (sheet === this && this.#commitHandler) continue;
      if (sheet.name.toLowerCase() === key)
        throw new Error(`Worksheet name already exists: ${next}`);
    }
    return next;
  }
  get state(): WorksheetState {
    return this.#state;
  }
  set state(state: WorksheetState) {
    // ExcelJS leaves out an undefined state, which shows the sheet. It cannot write null.
    const next = state === undefined ? 'visible' : state;
    checkState(next);
    this.#state = next;
  }
  destroy(): void {
    this.workbook.removeWorksheetEx(this);
  }
  /** @internal A detached or still staged row cannot publish column handles. */
  observeCells(row: Row, through: number): void {
    if (
      through > this.#seenThrough &&
      this.#rows.get(row.number) === row &&
      !this.#prepareRowView
    ) {
      checkColumn(through);
      this.#observeColumn(through);
    }
  }

  #observeColumn(through: number): void {
    this.#seenThrough = Math.max(this.#seenThrough, through);
    if (this.#columnView) this.#extendColumns(through);
  }

  #extendColumns(through: number): void {
    while (this.#columns.length < through)
      this.#columns.push(new Column(this, this.#columns.length + 1));
  }

  get columns(): readonly Column[] {
    this.#extendColumns(this.#seenThrough);
    return (this.#columnView ??= readOnlyView(this.#columns));
  }

  /** @internal A read of columns alone should never add model or XML definitions. */
  storedColumns(): readonly Column[] {
    let count = this.#columns.length;
    while (count > this.#definedThrough) {
      const column = this.#columns[count - 1]!;
      if (
        column.header !== undefined ||
        column.width !== undefined ||
        column.styleIdentity ||
        !column.isDefault
      )
        break;
      count--;
    }
    return this.#columns.slice(0, count);
  }

  #columnNumber(column: number | string): number {
    const number =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    checkColumn(number);
    return number;
  }

  getColumn(column: number | string): Column {
    const number = this.#columnNumber(column);
    this.#extendColumns(number);
    this.#definedThrough = Math.max(this.#definedThrough, number);
    return this.#columns[number - 1]!;
  }

  /** A group becomes a merged header above its child columns. */
  set columns(definitions: readonly (ColumnDefinition | ColumnGroup)[]) {
    const layout = columnLayout(definitions);
    this.#setColumns(layout.leaves, true, undefined, layout.groups && layout);
  }
  /** @internal A header assignment starts at row one. Check it before
   * replacing any definitions, column keys or styles. */
  checkHeaderWrite(): void {
    this.#checkOpen(1);
  }
  /** @internal Restore column definitions without overwriting edited headers. */
  loadColumns(
    definitions: readonly ColumnDefinition[],
    bindings?: WorksheetModel['columnKeys'],
  ): void {
    this.#setColumns(definitions, false, bindings);
    this.#columns.forEach((column, i) => {
      column.width = definitions[i]?.width;
    });
  }
  #setColumns(
    definitions: readonly ColumnDefinition[],
    applyHeaders: boolean,
    bindings?: WorksheetModel['columnKeys'],
    grouped?: ColumnLayout,
  ) {
    if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
    const keys = new Map<string, number>();
    const headers: CellValue[][] = [];
    const columns = Array.from(definitions, (definition, index) => {
      const { column, lines } = Column.prepare(
        this,
        index + 1,
        definition,
        grouped?.groups?.[index],
      );
      headers.push(lines);
      // The last column with a key owns it, as in ExcelJS.
      if (bindings === undefined && column.key !== undefined) keys.set(column.key, column.number);
      return column;
    });

    if (bindings !== undefined) {
      if (!Array.isArray(bindings)) throw new TypeError('Invalid column key list');
      for (const entry of bindings) {
        if (!Array.isArray(entry) || entry.length !== 2)
          throw new TypeError('Invalid column key entry');
        const [key, number] = entry;
        if (
          typeof key !== 'string' ||
          !key ||
          keys.has(key) ||
          !Number.isInteger(number) ||
          number < 1 ||
          number > columns.length
        )
          throw new RangeError('Invalid column key or target');
        keys.set(key, number);
      }
    }
    if (applyHeaders && headers.some((lines) => lines.length)) this.checkHeaderWrite();
    const cells = applyHeaders
      ? headers.map((lines) =>
          lines.map((line) => checkCellImage(assignCellValue(line), this.workbook)),
        )
      : [];
    const merges = grouped ? this.#headerMerges(cells, grouped) : [];
    // Existing rows resolve keys through this same map, even after reconfiguration.
    this.#columns = columns;
    this.#columnView = undefined;
    this.#definedThrough = this.#seenThrough = columns.length;
    this.#keys.clear();
    for (const [key, col] of keys) this.#keys.set(key, col);
    cells.forEach((lines, index) => columns[index]!.applyHeader(lines));
    for (const range of merges) this.#merge(range, true);
  }
  // The merges that grouped headers still need. Refuses any other merge there.
  #headerMerges(cells: readonly CellValue[][], { groups, spans }: ColumnLayout): Range[] {
    const depth = cells.reduce((most, lines) => Math.max(most, lines.length), 0);
    checkHeaderSize(depth, cells.length);
    const planned = [...spans];
    cells.forEach(({ length }, i) => {
      // A header that ends above the deepest row covers the rows below it.
      if (length > groups![i]!.length && length < depth)
        planned.push(new Range(length, i + 1, depth, i + 1));
    });
    const missing = new Map(planned.map((range) => [range.range, range]));
    for (const merge of this.#merges.find(new Range(1, 1, depth, cells.length)))
      if (!missing.delete(merge.range))
        throw new Error(`Column headers overlap the merged cells ${merge.range}`);
    for (const range of missing.values()) {
      if (this.#tableList.some((table) => table.range.intersects(range)))
        throw new Error('Column headers would merge cells of a table');
      for (const cell of this.#existingCells(range))
        if (cell.isMerged) throw new Error(`Column headers overlap merged cell ${cell.address}`);
    }
    return [...missing.values()];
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
    this.#keys.set(key, column.number);
    this.#definedThrough = Math.max(this.#definedThrough, column.number);
  }
  deleteColumnKey(key: string): void {
    this.#keys.delete(key);
  }
  /** A key removed by an earlier visit still receives a callback with undefined. */
  eachColumnKey(visit: (column: Column | undefined, key: string) => void): void {
    for (const key of ColumnKeys.ordered(this.#keys)) visit(this.getColumnKey(key), key);
  }
  /** @internal */
  changeColumnKey(column: Column, key: string | undefined): void {
    if (this.existingColumn(column.number) !== column) throw new RangeError('Detached column');
    // A declaration is registered anew even when its spelling is unchanged.
    // Only remove a binding still owned by this column. An alias may have moved it.
    const previous = column.key;
    if (previous !== undefined && this.getColumnKey(previous) === column)
      this.deleteColumnKey(previous);
    if (key !== undefined) this.setColumnKey(key, column);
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
    formula = formulaText(formula);
    if (!formula.trim()) throw new RangeError('A filled range needs a formula');
    const range =
      typeof target === 'string'
        ? Range.parseCorners(target)
        : new Range(target.top, target.left, target.bottom, target.right);
    for (const merge of this.#merges.keys())
      if (merge.intersects(range)) throw new Error('Unmerge cells before filling formulas');
    const { top, left, bottom, right, tl, range: ref } = range;
    const makeValue = (first: boolean, result: FormulaResult | undefined): CellValue => {
      const cache = result === undefined ? {} : { result };
      if (first) return { formula, shareType, ref, ...cache };
      return shareType === 'shared' ? { sharedFormula: tl, ...cache } : (result ?? null);
    };
    if (typeof results === 'function') {
      this.#fillCallbacks(range, (row, col) =>
        makeValue(row === top && col === left, results(row, col)),
      );
      return;
    }
    const pending: CellValue[] = [];
    const matrix = Array.isArray(results?.[0]);
    for (let r = top; r <= bottom; r++) {
      const row = matrix ? (results as readonly (readonly FormulaResult[])[])[r - top] : undefined;
      if (matrix && !Array.isArray(row))
        throw new TypeError(`Expected an array of formula results for worksheet row ${r}`);
      for (let c = left; c <= right; c++) {
        const result = row
          ? row[c - left]
          : (results as readonly FormulaResult[] | undefined)?.[pending.length];
        const value = assignCellValue(makeValue(!pending.length, result));
        pending.push(checkCellImage(value, this.workbook));
      }
    }
    const updates = this.#ungroup(new CoveredGroups(this.#existingCells(range), range));
    let index = 0;
    for (let row = top; row <= bottom; row++) {
      for (let col = left; col <= right; col++) this.getCell(row, col).value = pending[index++]!;
    }
    for (const apply of updates) apply();
  }

  // The next callback can read every preceding result. Each nested fill
  // owns its own undo log. Non-callback inputs still validate in full first.
  #fillCallbacks(range: Range, valueAt: (row: number, col: number) => CellValue) {
    this.#checkOpen(range.top);
    const updates = this.#ungroup(new CoveredGroups(this.#existingCells(range), range));
    const undo = updates.map((apply) => apply());
    const newCells: Cell[] = [];
    const newRows: Row[] = [];
    this.#activeFills++;
    try {
      for (let r = range.top; r <= range.bottom; r++) {
        const existing = this.findRow(r);
        const row = existing ?? this.getRow(r);
        if (!existing) newRows.push(row);
        for (let c = range.left; c <= range.right; c++) {
          const held = row.findCell(c);
          const cell = held ?? row.getCell(c);
          if (!held) newCells.push(cell);
          const value = valueAt(r, c);
          if (this.findRow(r) !== row || row.findCell(c) !== cell)
            throw new Error('Formula fill target was replaced during callback');
          if (cell.isMerged) throw new Error('Unmerge cells before filling formulas');
          undo.push(cell.writeFillValue(value));
        }
      }
    } catch (error) {
      for (let i = undo.length - 1; i >= 0; i--) undo[i]!();
      for (const cell of newCells)
        if (cell.type === ValueType.Null && !cell.isMerged && cell.note === undefined)
          this.findRow(cell.row)?.dropCell(cell);
      for (const row of newRows)
        if (
          this.findRow(row.number) === row &&
          !row.allocatedWidth &&
          row.height === undefined &&
          !row.hidden &&
          !row.outlineLevel
        )
          this.#rows.delete(row.number);
      this.#recountRows();
      throw error;
    } finally {
      this.#activeFills--;
    }
  }

  /** @internal */
  get mergedRanges(): readonly Range[] {
    this.#prepareRowView?.();
    return [...this.#merges.keys()];
  }

  *#existingRows({ top, bottom }: Range): Generator<Row> {
    // Look up the rows of a short range on a long sheet.
    if (bottom - top < this.#rows.size) {
      for (let number = top; number <= bottom; number++) {
        const row = this.#rows.get(number);
        if (row) yield row;
      }
      return;
    }
    for (const row of this.#rows.values()) if (row.number >= top && row.number <= bottom) yield row;
  }

  *#existingCells(range: Range): Generator<Cell> {
    for (const row of this.#existingRows(range)) {
      yield* row.cellsBetween(range.left, range.right);
    }
  }

  /** @internal The allocated cells of a range. */
  cellsWithin(range: Range): Iterable<Cell> {
    return this.#existingCells(range);
  }

  mergeCells(...args: RangeArguments): void {
    this.#merge(mergeRange(args), true);
  }

  mergeCellsWithoutStyle(...args: RangeArguments): void {
    this.#merge(mergeRange(args), false);
  }

  /** @internal A reader counts the text of formulas that the merge takes apart. */
  mergeLoadedCells(range: Range, count: (formula: string) => void): void {
    this.#merge(range, false, count);
  }

  // Stage the formulas of the followers that remain without their master.
  #ungroup(groups: CoveredGroups, count?: (formula: string) => void) {
    const updates: ReturnType<Cell['prepareValue']>[] = [];
    if (groups.reach)
      for (const cell of this.#existingCells(groups.reach)) {
        const value = groups.ownFormula(cell);
        if (!value) continue;
        count?.(value.formula);
        updates.push(cell.prepareValue(value));
      }
    return updates;
  }

  #merge(range: Range, shareStyle: boolean, count?: (formula: string) => void): void {
    for (const table of this.#tableList)
      if (table.range.intersects(range)) throw new Error('Merge overlaps table');
    if (this.#merges.find(range).length) throw new Error('Cannot merge already merged cells');
    // Validate first, then connect only allocated cells. Future cells link on access.
    const cells = [...this.#existingCells(range)];
    if (cells.some((cell) => cell.isMerged)) throw new Error('Cannot merge already merged cells');
    const updates = this.#ungroup(new CoveredGroups(cells, range, range.tl), count);
    const anchor = this.getCell(range.top, range.left);
    for (const apply of updates) apply();
    this.#merges.set(range, anchor);
    this.#observeColumn(range.right);
    anchor.setAnchor(range.count === 1 ? 'single' : anchor, shareStyle);
    for (const cell of cells) if (cell !== anchor) cell.setAnchor(anchor, shareStyle);
    if (!shareStyle) Cell.linkStyles(cells);
    this.#lastRow = Math.max(this.#lastRow, range.bottom);
  }

  unMergeCells(...args: RangeArguments): void {
    const target = mergeRange(args);
    for (const range of this.#merges.find(target)) {
      for (const cell of this.#existingCells(range)) cell.setAnchor(undefined);
      this.#merges.delete(range);
      this.#cleared.add(range);
    }
  }

  /** @internal Capture shared editors even if the master has since replaced its own style. */
  *sharedMergeStyles() {
    for (const [range, anchor] of this.#merges) {
      const editor = anchor.mergeStyleEditor;
      if (editor) yield { ref: range.range, editor };
    }
  }

  /** @internal Find a pending follower without walking unallocated row spans. */
  *implicitColumnStyles(column: number) {
    for (const [range, anchor] of this.#merges) {
      if (column < range.left || column > range.right) continue;
      const link = anchor.mergeStyleLink;
      if (!link) continue;
      let row = Math.max(this.firstPendingRow, range.top + Number(column === range.left));
      while (row <= range.bottom && this.#rows.get(row)?.storedCell(column)) row++;
      if (row <= range.bottom) yield link;
    }
  }

  /** @internal Most row commits can skip range projection altogether. */
  get hasImplicitCells(): boolean {
    return this.#merges.size > 0 || !this.#cleared.empty;
  }

  /** @internal An absent editor means the position inherits its axis defaults. */
  *implicitStyleRanges(first: number, last: number) {
    for (const [range, anchor] of this.#merges)
      if (range.count > 1 && range.bottom >= first && range.top <= last)
        yield { range, anchor, editor: anchor.mergeStyleEditor };
    if (!this.#cleared.empty)
      for (const range of this.#cleared.outside(this.mergedRanges))
        yield { range, anchor: undefined, editor: undefined };
  }

  /** @internal Row markers for document export. Projections can overlap. */
  clearedRowSpans() {
    return this.#cleared.rowSpans();
  }

  /** @internal Preserve implicit positions without expanding them into model cells. */
  get clearedRanges(): string[] {
    return this.#cleared.references;
  }

  /** @internal Model rows have already been restored and validated. */
  loadClearedRanges(references: readonly string[]): void {
    if (!Array.isArray(references)) throw new TypeError('Invalid cleared ranges');
    const positions = new ClearedCells();
    let width = 0;
    for (const reference of references) {
      const area = Range.parse(reference);
      positions.add(area);
      width = Math.max(width, area.right);
    }
    this.#cleared = positions;
    this.#lastRow = Math.max(this.#lastRow, positions.lastRow);
    this.#observeColumn(width);
  }

  /** @internal Detached and staged rows do not own the live sheet's cleared cells. */
  clearedPositions(row: Row): ClearedCells | undefined {
    if (this.#cleared.empty || this.#rows.get(row.number) !== row) return undefined;
    return this.#cleared;
  }

  get dimensions(): Dimensions {
    this.#prepareRowView?.();
    let top = Infinity,
      left = Infinity,
      bottom = 0,
      right = 0;
    for (const row of this.#rows.values()) {
      for (const cell of row.allocatedCells()) {
        if (!cell.used && !cell.directMerge) continue;
        top = Math.min(top, cell.row);
        left = Math.min(left, cell.col);
        bottom = Math.max(bottom, cell.row);
        right = Math.max(right, cell.col);
      }
    }
    // The master was considered above. Only followers contribute unconditionally.
    // In a single-column or single-row merge they start past the master.
    for (const range of this.#merges.keys()) {
      if (range.count === 1) continue;
      top = Math.min(top, firstFollower(range, 'row'));
      left = Math.min(left, firstFollower(range, 'column'));
      bottom = Math.max(bottom, range.bottom);
      right = Math.max(right, range.right);
    }
    const dimensions = new Dimensions();
    if (bottom) dimensions.expand(top, left, bottom, right);
    return dimensions;
  }

  get hasMerges(): boolean {
    this.#prepareRowView?.();
    return this.#merges.size > 0;
  }
  get lastRow(): Row | undefined {
    this.#prepareRowView?.();
    return this.findRow(this.#lastRow);
  }
  get lastColumn(): Column | undefined {
    const count = this.columnCount;
    return count ? this.getColumn(count) : undefined;
  }
  get columnCount(): number {
    this.#prepareRowView?.();
    let last = 0;
    const followers = followerCoverage(this.#merges.keys(), 'row');
    for (const range of this.#merges.keys())
      if (range.count > 1) last = Math.max(last, range.right);
    // A lazily merged row can contain a farther blank left by an earlier merge.
    if (!this.#cleared.empty)
      for (const span of followers.spans)
        last = Math.max(last, this.#cleared.width(span.start, span.end));
    for (const row of this.#rows.values())
      if (row.hasAllocatedValues || followers.contains(row.number))
        last = Math.max(last, row.allocatedWidth);
    return last;
  }
  get actualColumnCount(): number {
    this.#prepareRowView?.();
    const columns = new Set<number>();
    const followers = followerCoverage(this.#merges.keys(), 'column');
    for (const row of this.#rows.values()) {
      for (const cell of row.allocatedCells()) {
        if (cell.type !== ValueType.Null && !followers.contains(cell.col)) columns.add(cell.col);
      }
    }
    return followers.count + columns.size;
  }

  /** maxMergedCells bounds positions through the last merged follower on each row. */
  getSheetValues(options: { maxMergedCells?: number } = {}): RowValues[] {
    const values: RowValues[] = [];
    for (const row of valueRows(this, 'live', options.maxMergedCells))
      values[row.number] = row.values;
    return values;
  }

  findRows(start: number | string, length: number): Row[] {
    start = rowNumber(start);
    if (!Number.isSafeInteger(length)) throw new RangeError('Row count must be an integer');
    const count = Math.max(0, Math.min(length, this.rowCount - start + 1));
    const result = new Array<Row>(count);
    const first = Math.max(start, this.#committedThrough + 1);
    const end = start + count;
    for (const n of this.#cleared.rows(first, end)) if (!this.#rows.has(n)) this.#createRow(n);
    // Adjacent merges can span the same million rows. Visit the union once.
    for (const span of followerCoverage(this.#merges.keys(), 'row').spans) {
      const last = Math.min(end - 1, span.end);
      for (let n = Math.max(first, span.start); n <= last; n++)
        if (!this.#rows.has(n)) this.#createRow(n);
    }
    for (const [n, row] of this.#rows) if (n >= start && n < start + count) result[n - start] = row;
    return result;
  }

  /** @internal Validate a shared link before moving or serializing the group. */
  checkedFormulaMaster(cell: Cell, address: string) {
    const { row, col } = parseAddress(address);
    const origin = this.findCell(row, col);
    const source = origin?.value;
    if (
      !origin ||
      origin.master !== origin ||
      !source ||
      typeof source !== 'object' ||
      !isFormulaMaster(source) ||
      source.shareType === 'array' ||
      cell.row < origin.row ||
      cell.col < origin.col
    )
      throw new Error('Invalid shared formula master at ' + cell.address);
    return { origin, ref: source.ref };
  }

  /** @internal A streaming sheet can retain a formula without retaining its row. */
  formulaSource(address: string): { formula: string; row: number; col: number } | undefined {
    const { row, col } = parseAddress(address);
    const origin = this.findCell(row, col);
    const value = origin?.value;
    if (
      !origin ||
      origin.master !== origin ||
      !value ||
      typeof value !== 'object' ||
      !isFormulaMaster(value) ||
      value.shareType === 'array'
    )
      return undefined;
    return { formula: value.formula, row: origin.row, col: origin.col };
  }
  // Resolve and validate both coordinates before getRow can allocate anything.
  // An explicit column key wins over a label or decimal index, as on Row.
  #coordinates(address: number | string, column: number | string | undefined) {
    if (column === undefined) {
      if (typeof address !== 'string') throw new TypeError('Missing column number');
      // A local range selects its first written endpoint, even when reversed.
      // Validate the second endpoint too, without normalizing the rectangle.
      const separator = address.indexOf(':');
      if (separator < 0) return parseAddress(address);
      const first = parseAddress(address.slice(0, separator));
      parseAddress(address.slice(separator + 1));
      return first;
    }
    if (typeof address !== 'number' && (typeof address !== 'string' || !/^\d{1,7}$/.test(address)))
      throw new RangeError('Invalid row coordinate');
    if (typeof column !== 'number' && typeof column !== 'string')
      throw new RangeError('Invalid column coordinate');
    const row = typeof address === 'number' ? address : Number(address);
    checkRow(row);
    if (typeof column === 'number') {
      checkColumn(column);
      return { row, col: column };
    }
    // ExcelJS treats a canonical column number as a coordinate here, even
    // when row.getCell and getColumn resolve the same string as a key.
    const decimal = /^\d{1,5}$/.test(column) ? Number(column) : undefined;
    if (decimal !== undefined && column[0] !== '0' && decimal <= MAX_COLUMNS)
      return { row, col: decimal };
    const col = this.#keys.get(column) ?? decimal ?? columnNumber(column);
    checkColumn(col);
    return { row, col };
  }
  findCell(address: string): Cell | undefined;
  findCell(row: number | string, column: number | string): Cell | undefined;
  findCell(address: string | number, column?: number | string): Cell | undefined {
    const { row, col } = this.#coordinates(address, column);
    return this.#lookupRow(row, col)?.findCell(col);
  }

  get rowCount(): number {
    this.#prepareRowView?.();
    return this.#lastRow;
  }

  get actualRowCount(): number {
    this.#prepareRowView?.();
    const followers = followerCoverage(this.#merges.keys(), 'row');
    let count = followers.count;
    for (const row of this.#rows.values())
      if (!followers.contains(row.number) && row.hasAllocatedValues) count++;
    return count;
  }

  getRows(start: number | string, length: number): Row[] | undefined {
    const first = rowNumber(start);
    if (!Number.isInteger(length)) throw new RangeError('Row count must be an integer');
    if (length < 1) return undefined;
    checkRow(first + length - 1);
    return Array.from({ length }, (_, index) => this.getRow(first + index));
  }

  findRow(row: number | string): Row | undefined {
    return this.#lookupRow(decimalIndex(row) as number);
  }

  // A missed cell lookup must not materialize a row just because another
  // column on that row belongs to a merge.
  #lookupRow(row: number, column?: number): Row | undefined {
    this.#prepareRowView?.();
    const current = this.#rows.get(row);
    if (current || row <= this.#committedThrough || !Number.isInteger(row)) return current;
    if (column === undefined ? this.#cleared.width(row) : this.#cleared.contains(row, column))
      return this.#createRow(row);
    const area = { top: row, left: column ?? 1, bottom: row, right: column ?? MAX_COLUMNS };
    return this.#merges.find(area).length ? this.#createRow(row) : undefined;
  }

  getRow(row: number | string): Row {
    row = rowNumber(row);
    this.#checkOpen(row);
    this.#prepareRowView?.();
    return this.#rows.get(row) ?? this.#createRow(row);
  }

  /** @internal Only the worksheet can publish a changed merge registry. */
  spliceRowCells(
    row: Row,
    start: number,
    count: number,
    insert: readonly (CellValue | undefined)[],
  ): void {
    const { merges, formulas } = this.#checkGridEdit({
      axis: 'column',
      start,
      remove: count,
      insert: insert.length,
      onlyRow: row.number,
    });
    if (merges.changed && this.findRow(row.number) !== row) throw new Error('Detached row');
    const styles = new StyleValidation();
    const areas = merges.areas([row.number]).get(row.number);
    const pending = row.prepareSplice(start, count, insert, formulas, areas, true, styles);
    const cleared = this.clearedPositions(row)?.spliceColumns(
      start,
      count,
      insert.length,
      row.number,
    );
    if (merges.changed) {
      const delta = insert.length - count;
      const staged = new Map<Range, Cell>();
      merges.stage(staged, [row], {
        moved: (cell) => pending.cells.get(cell.col + delta)!,
        relocated: (cell, number, col) => cell.relocated(number, col, styles, formulas),
        place: pending.place,
      });
      this.#publishMerges(staged, merges);
    }
    formulas.publish();
    pending.publish();
    if (formulas.changed) this.#refreshTables();
    if (cleared) this.#cleared = cleared;
    this.observeCells(row, row.allocatedWidth);
  }

  #refreshTables(): void {
    for (const table of this.getTables()) table.refreshFormulas();
  }

  // Stage the edit of every table, merge and formula group before editing cells.
  #checkGridEdit(splice: GridSplice) {
    if (this.#commitHandler && (this.#closed || this.#committedThrough))
      throw new Error('Cannot splice after row commit');
    const { axis, start, remove, insert, onlyRow } = splice;
    // The outer edit has already decided where every row goes.
    if (this.#prepareRowView && onlyRow === undefined) throw nestedEdit();
    const moves = this.#prepareMoves(splice);
    const tables: TableEdit[] = [];
    // A committed rename keeps the original registry key until reload.
    for (const [key, table] of Object.entries(this.#tables)) {
      const edit = table.prepareSplice(splice);
      if (edit === 'remove') tables.push(() => () => this.removeTable(key));
      else if (edit) tables.push(edit);
    }
    const merges = new MergeEdits(this.#merges, splice);
    const move: MoveFormula = (formula) => moves?.formula(formula, true) ?? formula;
    const formulas = new FormulaEdits(splice, moves && move);
    // An equal-size replacement leaves every coordinate past its end in
    // place. A size change can also move any later cell on this axis.
    const end = remove === insert ? start + remove - 1 : Infinity;
    for (const row of this.#rows.values())
      for (const cell of row.storedCells()) {
        if (cell.hasMergeLinks) {
          const position = axis === 'row' ? cell.row : cell.col;
          if (start <= position && position <= end && (onlyRow ?? cell.row) === cell.row)
            throw new Error('Unmerge cells before moving a linked cell');
        }
        formulas.check(cell);
      }
    const references = moves ? this.#stageReferences(moves) : [];
    return { tables, merges, formulas, references, move, moves };
  }

  // Only whole rows and columns of a workbook that adjusts references move them.
  #prepareMoves(splice: GridSplice): ReferenceMoves | undefined {
    const { workbook } = this;
    if (
      !workbook.movesReferences ||
      splice.onlyRow !== undefined ||
      splice.remove === splice.insert
    )
      return undefined;
    const sheets = workbook.registeredWorksheets;
    // Staged rows would miss the moves of a nested edit.
    if (sheets.some((sheet) => sheet.#prepareRowView)) throw nestedEdit();
    return new ReferenceMoves(sheets.includes(this) ? this.name : undefined, splice);
  }

  // Every sheet and name can refer to the edited sheet. The cells of the
  // sheet itself are staged together with their move.
  #stageReferences(moves: ReferenceMoves): (() => void)[] {
    const { workbook } = this;
    const sheets = workbook.registeredWorksheets;
    const registered = sheets.includes(this);
    const updates = registered ? workbook.definedNames.prepareFormulas(moves) : [];
    for (const sheet of registered ? sheets : [this]) {
      const own = sheet === this;
      const move = (formula: string) => moves.formula(formula, own);
      if (!own) {
        const formulas = new FormulaEdits(unmoved, move);
        for (const row of sheet.#rows.values())
          for (const cell of row.storedCells()) formulas.check(cell);
        updates.push(() => {
          formulas.publish();
          if (formulas.changed) sheet.#refreshTables();
        });
      }
      for (const table of sheet.getTables()) updates.push(table.prepareReferences(move));
    }
    return updates;
  }

  *#storedCells(): Iterable<Cell> {
    for (const row of this.#rows.values()) yield* row.storedCells();
  }

  // Rules can refer to the edited sheet from every sheet. The other ranges belong
  // to this one. All inserted values have been read, so no getter runs any more.
  #stageRanges(moves: ReferenceMoves, merges: MergeEdits): (() => void)[] {
    const { lines } = moves;
    const updates: (() => void)[] = [];
    const registered = this.workbook.registeredWorksheets;
    const sheets = registered.includes(this) ? registered : [this];
    const validations = new Set<DataValidations>();
    const kept = new KeptMoves(moves);
    for (const sheet of sheets) {
      const own = sheet === this;
      const formats = moveConditionalFormatting(sheet.#conditional, moves, own);
      if (formats)
        updates.push(() => {
          formats.publish();
          sheet.#conditional = formats.groups as ConditionalGroup[];
        });
      const content = kept.stage(sheet, own);
      if (content) updates.push(content);
      for (const [object] of sheet.addedObjects()) {
        // The text of a shape is no reference.
        if (isShape(object)) continue;
        const apply = stageChart(object, moves, own);
        if (apply) updates.push(() => void (apply() || sheet.removeChart(object)));
      }
      for (const pivot of sheet.#pivotTables) {
        const apply = stagePivotTable(pivot, moves, own);
        if (apply) updates.push(() => void (apply() || sheet.removePivotTable(pivot)));
      }
      const rules = sheet.#validations;
      if (!own && validations.has(rules)) continue;
      if (!own) validations.add(rules);
      // Sheets can share their rules, but only the cells of this one move.
      const shared = own && sheets.some((other) => other !== this && other.#validations === rules);
      const apply = rules.prepareMoves(moves, own, own ? [...merges.displaced()] : [], shared);
      updates.push(() => (sheet.#validations = apply()));
    }

    if (this.#filter !== undefined) {
      const filter = moveFilter(this.#filter, lines);
      const criteria = filterCriteria(this);
      const moved = criteria && moveFilterCriteria(criteria, lines);
      if (filter !== this.#filter)
        updates.push(() => {
          this.#filter = filter;
          restoreFilterCriteria(this, moved);
        });
    }
    updates.push(moveDrawings(this, () => this.#storedCells(), lines));
    const page = this.#page;
    const print = movePrintRanges(page, lines);
    if (print.size) {
      const shared = sheets.some((sheet) => sheet !== this && sheet.#page === page);
      updates.push(() => {
        const target = shared || Object.isFrozen(page) ? { ...page } : page;
        for (const [key, area] of print)
          if (area === undefined) delete target[key];
          else target[key] = area;
        this.#page = target;
      });
    }
    const breaks = moveRowBreaks(this.#breaks, lines);
    const ignored = moveIgnoredErrors(this.#ignoredErrors, lines);
    updates.push(() => {
      this.#breaks = breaks;
      this.#ignoredErrors = ignored;
    });
    return updates;
  }

  insertRow<T>(pos: number | string, value: ImportedRow<T>, style?: string): Row;
  insertRow(pos: number | string, value: RowInput, style?: string): Row;
  insertRow(pos: number | string, value: RowInput, style = 'n'): Row {
    return this.insertRows(pos, [value], style)[0]!;
  }

  insertRows<T extends readonly unknown[]>(
    pos: number | string,
    values: ImportedRows<T>,
    style?: string,
  ): Row[];
  insertRows(pos: number | string, values: readonly RowInput[], style?: string): Row[];
  insertRows(pos: number | string, values: readonly RowInput[], style = 'n'): Row[] {
    return this.#editRows(rowNumber(pos), 0, values, insertionStyle(style));
  }

  spliceRows<T extends (readonly unknown[])[]>(
    start: number | string,
    count: number,
    ...insert: DynamicArray<T, unknown[]>
  ): void;
  spliceRows(start: number | string, count: number, ...insert: RowInput[]): void;
  spliceRows(start: number | string, count: number, ...insert: RowInput[]): void {
    this.#editRows(rowNumber(start), count, insert, 'n');
  }

  duplicateRow(row: number | string, count = 1, insert = false): void {
    const rowNum = rowNumber(row);
    if (!Number.isSafeInteger(count) || count < 0) throw new RangeError('Invalid duplicate count');
    if (!count) return;
    checkRow(rowNum + count);
    const source =
      this.#rows.get(rowNum) ?? new Row(this, rowNum, this.#keys, undefined, this.#merges);
    // Row snapshots expand direct links into ordinary values. The splice
    // preflight still protects both endpoints against movement or removal.
    if (source.allocatedCells().some((cell) => cell.hasManualMergeRefs))
      throw new Error('Cannot duplicate a row with manual merge references');
    const values = source.values;
    const start = rowNum + 1;
    const remove = insert ? 0 : count;
    // A merge that continues below the copies grows around them. Its single
    // value stays in the master.
    const merges = new MergeEdits(this.#merges, { axis: 'row', start, remove, insert: count });
    for (const range of merges.covering())
      for (let col = range.left; col <= range.right; col++) delete values[col];
    // Reuse one sparse row for plain values. Only the grouped records need
    // different coordinates in each copy, before the staged rows go live.
    const grouped = new Map<number, (rows: number, move: MoveFormula) => CellValue>();
    const extended = new Set<Cell>();
    values.forEach((value, col) => {
      if (!value || typeof value !== 'object') return;
      if (!isFormulaFollower(value) && !(isFormulaMaster(value) && value.ref)) {
        // A link from a file can have a longer tip than a new one may get.
        if ('hyperlink' in value) {
          grouped.set(col, () => value);
          delete values[col];
        }
        // The copy repeats the formula that its source has after the edit.
        if (insert && isFormulaMaster(value) && this.workbook.movesReferences) {
          grouped.set(col, (_rows, move) => ({ ...value, formula: move(value.formula) }));
          delete values[col];
        }
        return;
      }
      const cell = source.findCell(col)!;
      const { master, formula } = cell;
      const array = isFormulaMaster(value) && value.shareType === 'array';
      const { origin, ref } = isFormulaFollower(value)
        ? this.checkedFormulaMaster(master, value.sharedFormula)
        : { origin: master, ref: value.ref };
      const range = ref === undefined ? undefined : Range.parse(ref);
      if (
        (range && (range.tl !== origin.address || !range.containsEx(master))) ||
        (array && master !== cell)
      )
        throw new Error('Cannot duplicate a row containing partially grouped cells');
      // The copies join a group that has cells in other rows. The document
      // writer infers the bounds of an undeclared group from its links.
      const joined =
        !array && (range ? range.top < rowNum || range.bottom > rowNum : origin.row < rowNum);
      if (master !== cell) {
        // A merge repeats the formula of its first cell, which alone is in the group.
        grouped.set(col, (rows, move) =>
          ungroupedFormula(value, translateFormula(move(formula!), joined ? rows : 0, 0)),
        );
        delete values[col];
        return;
      }
      if (joined) {
        void origin.valueSnapshot;
        extended.add(origin);
        if (isFormulaMaster(value)) values[col] = sharedFollower(value, origin.address);
        return;
      }
      grouped.set(col, (rows, move) => {
        const source = isFormulaMaster(value) ? { ...value, formula: move(value.formula) } : value;
        return offsetFormulaGroup(source, rows, 0);
      });
      delete values[col];
    });
    const copyStyles = source.duplicationStyles();
    this.#editRows(start, remove, Array<RowInput>(count).fill(values), 'n', {
      fill: (target, move) => {
        for (const [col, value] of grouped)
          target.getCell(col).loadValue(value(target.number - rowNum, move));
        copyStyles(target);
      },
      // The masters are above the edited rows. These assignments cannot fail.
      publish: () => {
        for (const origin of extended) origin.extendSharedRange(rowNum + count);
      },
    });
  }

  #formatSource(number: number): Row | undefined {
    const row = this.#rows.get(number);
    if (row || number <= this.#committedThrough) return row;
    // The bottom of a merge can be the preceding row without a stored handle.
    return this.#merges.inRow(number).some((range) => range.bottom === number)
      ? new Row(this, number, this.#keys, undefined, this.#merges)
      : undefined;
  }

  #publishMerges(staged: ReadonlyMap<Range, Cell>, edits: MergeEdits, follow = true) {
    this.#merges.clear();
    for (const [range, anchor] of staged) {
      this.#merges.set(range, anchor);
      this.#observeColumn(range.right);
    }
    for (const { from, to, range, next } of edits.publish())
      if (follow) this.dataValidations.follow(from.address, range, to.address, next);
  }

  #readInsertedRows(
    start: number,
    values: readonly RowInput[],
    delta: number,
    pending: Map<number, Row>,
    merges: MergeMap,
    covering: readonly Range[],
    cleared: ClearedCells,
  ): { added: Row[]; exposed: boolean } {
    const added: Row[] = [];
    const size = values.length;
    if (!size) return { added, exposed: false };
    const grid = this.#rows;
    const originalMerges = this.#merges;
    const originalCleared = this.#cleared;
    const last = this.#lastRow;
    const discardLast = delta < 0 && start === last;
    const parent = this.#prepareRowView;
    let complete = false;
    let projected: GridMap<Row> | undefined;
    const reservation = this.#appendThrough;
    const end = start + size - 1;
    let shiftedEnd = end;

    // Ordinary inputs never inspect the worksheet. Build a sparse view only
    // when a getter needs the shifted tail or a row currently being filled.
    this.#prepareRowView = () => {
      if (projected || this.#rows !== grid) return;
      projected = new GridMap<Row>();
      for (const [n, row] of grid) if (n < start) projected.set(n, row);
      // An insertion beyond the last row reveals one input at a time.
      // Keep the rest reserved so a nested append cannot take their places.
      let visible = added.at(-1)?.number ?? Math.min(last, start - 1);
      for (const [n, row] of pending) {
        projected.set(n, row);
        visible = Math.max(visible, n);
      }
      for (const range of merges.keys()) visible = Math.max(visible, range.bottom);
      for (const row of added) projected.set(row.number, row);
      this.#rows = projected;
      this.#merges = merges;
      this.#cleared = cleared;
      visible = Math.max(visible, cleared.lastRow);
      shiftedEnd = Math.max(end, visible);
      this.#lastRow = visible;
      this.#appendThrough = Math.max(reservation, end);
    };
    const covered = (col: number) =>
      covering.find((range) => range.left <= col && col <= range.right);
    const stage = (row: Row) => {
      if (!discardLast) row.height = grid.get(row.number)?.height;
      added.push(row);
      if (projected && this.#rows === projected) {
        projected.set(row.number, row);
        this.#lastRow = Math.max(this.#lastRow, row.number);
      }
    };
    try {
      for (let i = 0; i < size; i++)
        Row.stage(this, start + i, this.#keys, values[i], merges, covered, stage);
      complete = true;
      return { added, exposed: projected !== undefined };
    } finally {
      this.#prepareRowView = parent;
      // A getter may still hold rows of an edit that failed.
      if (!complete)
        for (const row of [...added, ...(delta ? pending.values() : [])]) row.detach(false);
      if (projected && this.#rows === projected) {
        this.#rows = grid;
        this.#merges = originalMerges;
        this.#cleared = originalCleared;
        this.#lastRow = last;
        this.#appendThrough = reservation;
        for (const [n, row] of projected) {
          // A lookup may have allocated a sparse row or merge follower.
          if (n < start) {
            if (grid.has(n)) continue;
          } else {
            if (n <= end || pending.has(n)) continue;
            pending.set(n, row);
            // Only independent appends beyond both tails survive rollback.
            if (n <= last || n <= shiftedEnd) continue;
          }
          row.useMerges(originalMerges);
          grid.set(n, row);
          this.#lastRow = Math.max(this.#lastRow, n);
        }
      }
    }
  }

  #editRows(
    start: number,
    count: number,
    values: readonly RowInput[],
    style: string,
    duplicate?: { fill: (target: Row, move: MoveFormula) => void; publish: () => void },
  ): Row[] {
    checkSplice('row', start, count, values.length);
    if (!count && !values.length) return [];
    const after = start + count;
    const delta = values.length - count;
    const edits = this.#checkGridEdit({ axis: 'row', start, remove: count, insert: values.length });
    const { formulas } = edits;
    // Staged rows start with an empty registry. Otherwise a destination inside
    // an old merge would forward its writes to a live master before validation.
    const merges = edits.merges.changed ? new MergeMap() : this.#merges;
    const styles = new StyleValidation();
    const pending = new Map<number, Row>();
    for (const [number, row] of this.#rows) {
      if (number < after) continue;
      checkRow(number + delta);
      pending.set(
        number + delta,
        delta ? row.relocated(number + delta, merges, styles, formulas) : row,
      );
    }
    const placed: (() => void)[] = [];
    if (edits.merges.changed)
      edits.merges.stage(merges, this.#rows.values(), {
        moved: (cell) => pending.get(cell.row + delta)!.getCell(cell.col),
        relocated: (cell, row, col) => cell.relocated(row, col, styles, formulas),
        place: (cell) => {
          let row = pending.get(cell.row);
          if (!row)
            pending.set(cell.row, (row = new Row(this, cell.row, this.#keys, undefined, merges)));
          // Without a shift the later rows are live until publication.
          if (delta) row.place(cell);
          else placed.push(() => row.place(cell));
        },
      });
    const grid = this.#rows;
    const cleared = this.#cleared.spliceRows(start, count, values.length);
    const { added, exposed } = this.#readInsertedRows(
      start,
      values,
      delta,
      pending,
      merges,
      edits.merges.covering(),
      cleared,
    );
    // A getter assigned a new model. All staged rows belong to the old one.
    if (grid !== this.#rows) return added;
    if (duplicate) for (const row of added) duplicate.fill(row, edits.move);
    const previous = style.startsWith('i') ? this.#formatSource(start - 1) : undefined;
    const original = style.startsWith('o');
    const mode = style.endsWith('+') ? 'all' : 'populated';
    const tables = edits.tables.map((edit) => edit(added));
    // Validate the range movement before i+ can allocate source cells.
    const ranges = edits.moves ? this.#stageRanges(edits.moves, edits.merges) : [];
    const { workbook } = this;
    workbook.definedNames.splice(this, 'row', start, count, added.length, workbook.movesReferences);
    if (previous || original)
      for (const row of added) {
        const source = original ? pending.get(row.number + delta) : previous;
        if (source) row.copyFormatting(source, mode);
      }
    for (const apply of placed) apply();
    if (edits.merges.changed) {
      this.#publishMerges(merges, edits.merges, !edits.moves);
      for (const row of added) row.useMerges(this.#merges);
      for (const row of pending.values()) row.useMerges(this.#merges);
    }
    this.#cleared = cleared;
    const staged = new Map(pending);
    for (const row of added) staged.set(row.number, row);
    // Rows stay at their positions and take over the staged content. A callback
    // may already hold the staged rows, so publish those as they are.
    for (const [n, row] of grid) {
      const next = staged.get(n);
      if (n < start || next === row) continue;
      if (next && !exposed) {
        row.adopt(next, n >= after);
        staged.set(n, row);
        continue;
      }
      row.detach(n >= after);
      grid.delete(n);
    }
    for (const [n, row] of staged) grid.set(n, row);
    const inserted = added.map((row) => staged.get(row.number)!);
    for (const row of inserted) this.observeCells(row, row.allocatedWidth);
    formulas.publish();
    duplicate?.publish();
    for (const apply of tables) apply();
    for (const apply of [...edits.references, ...ranges]) apply();
    if (duplicate || formulas.changed) this.#refreshTables();
    this.#recountRows();
    return inserted;
  }

  spliceColumns<T extends (readonly unknown[])[]>(
    start: number,
    count: number,
    ...insert: DynamicArray<T, unknown[]>
  ): void;
  spliceColumns(
    start: number,
    count: number,
    ...insert: (readonly (CellValue | undefined)[])[]
  ): void;
  spliceColumns(
    start: number,
    count: number,
    ...insert: (readonly (CellValue | undefined)[])[]
  ): void {
    checkSplice('column', start, count, insert.length);
    if (!count && !insert.length) return;
    const splice: GridSplice = { axis: 'column', start, remove: count, insert: insert.length };
    const edits = this.#checkGridEdit(splice);
    const { formulas } = edits;
    const delta = insert.length - count;
    const styles = new StyleValidation();
    const layout = prepareColumnSplice(
      this,
      this.#columns,
      this.#seenThrough,
      this.#rows.values(),
      this.#keys,
      start,
      count,
      insert.length,
      styles,
    );
    const rows = new Map(this.#rows);
    for (const values of insert) {
      if (values.length) checkRow(values.length);
      values.forEach((value, i) => {
        if (value !== undefined && !rows.has(i + 1))
          rows.set(i + 1, new Row(this, i + 1, this.#keys, undefined, this.#merges));
      });
    }
    const areas = edits.merges.areas(rows.keys());
    const pending = new Map<number, ReturnType<Row['prepareSplice']>>();
    for (const [number, row] of rows) {
      pending.set(
        number,
        row.prepareSplice(
          start,
          count,
          insert.map((values) => values[number - 1]),
          formulas,
          areas.get(number),
          false,
          styles,
        ),
      );
    }
    const merges = new Map<Range, Cell>();
    if (edits.merges.changed)
      edits.merges.stage(merges, this.#rows.values(), {
        moved: (cell) => pending.get(cell.row)!.cells.get(cell.col + delta)!,
        relocated: (cell, row, col) => cell.relocated(row, col, styles, formulas),
        place: (cell) => pending.get(cell.row)!.place(cell),
      });
    const tables = edits.tables.map((edit) => edit([]));
    const cleared = this.#cleared.spliceColumns(start, count, insert.length);
    const ranges = edits.moves ? this.#stageRanges(edits.moves, edits.merges) : [];
    const { workbook } = this;
    workbook.definedNames.splice(
      this,
      'column',
      start,
      count,
      insert.length,
      workbook.movesReferences,
    );
    this.#cleared = cleared;
    // The published handles stay at their positions. Extend the same array
    // so an existing read-only view sees the newly reached columns.
    for (let i = this.#columns.length; i < layout.columns.length; i++)
      this.#columns.push(layout.columns[i]!);
    this.#definedThrough = this.#columns.length;
    this.#seenThrough = this.#definedThrough;
    layout.publish();
    if (edits.merges.changed) this.#publishMerges(merges, edits.merges, !edits.moves);
    for (const edit of pending.values()) edit.publish();
    formulas.publish();
    for (const apply of tables) apply();
    for (const apply of [...edits.references, ...ranges]) apply();
    if (formulas.changed) this.#refreshTables();
    for (const [n, row] of rows) {
      this.#rows.set(n, row);
      this.#lastRow = Math.max(n, this.#lastRow);
    }
    // A removed rectangle may have extended beyond the last allocated row.
    if (edits.merges.removed) this.#recountRows();
  }

  addRows<T extends readonly unknown[]>(values: ImportedRows<T>, style?: string): Row[];
  addRows(values: readonly RowInput[], style?: string): Row[];
  addRows(values: readonly RowInput[], input = 'n'): Row[] {
    const style = insertionStyle(input);
    if (!values.length) return [];
    this.#prepareRowView?.();
    this.#checkOpen(this.#lastRow + 1);
    const rows: Row[] = [];
    let grid = this.#rows;
    let parentReservation = this.#appendThrough;
    let firstLive = 0;
    try {
      // Reserve before evaluating cell getters. A nested append may publish
      // its own rows, but never occupies a position held by this batch.
      values.forEach((value) => {
        if (grid !== this.#rows) {
          // A model assignment detached every row staged so far.
          grid = this.#rows;
          parentReservation = 0;
          firstLive = rows.length;
        }
        const number = Math.max(this.#lastRow, this.#appendThrough) + 1;
        checkRow(number);
        this.#appendThrough = number;
        // A getter could merge this row into an existing master. Keep staged
        // values independent of live anchors until the destination is checked.
        rows.push(new Row(this, number, this.#keys, value));
      });
      if (grid !== this.#rows || firstLive === rows.length) return rows;
      this.#checkOpen(rows[firstLive]!.number);
      if (this.#lastRow >= rows[firstLive]!.number) {
        const followers = followerCoverage(this.#merges.keys(), 'row');
        for (let i = firstLive; i < rows.length; i++) {
          const n = rows[i]!.number;
          if (grid.has(n) || followers.contains(n))
            throw new Error('Pending append row is occupied');
        }
      }
      // Wait until every input has passed validation before visiting blanks.
      if (style.startsWith('i')) {
        const mode = style.endsWith('+') ? 'all' : 'populated';
        let previous: Row | undefined;
        for (let i = firstLive; i < rows.length; i++) {
          const row = rows[i]!;
          if (previous?.number !== row.number - 1) previous = this.#formatSource(row.number - 1);
          if (previous) row.copyFormatting(previous, mode);
          previous = row;
        }
      }
      for (let i = firstLive; i < rows.length; i++) {
        const row = rows[i]!;
        row.useMerges(this.#merges);
        grid.set(row.number, row);
        this.observeCells(row, row.allocatedWidth);
      }
      this.#lastRow = Math.max(this.#lastRow, rows.at(-1)!.number);
      return rows;
    } finally {
      if (grid === this.#rows) this.#appendThrough = parentReservation;
    }
  }

  addRow<T>(values: ImportedRow<T>, style?: string): Row;
  addRow(values: RowInput, style?: string): Row;
  addRow(values: RowInput, style = 'n'): Row {
    return this.addRows([values], style)[0]!;
  }

  #createRow(number: number, rows = this.#rows, merges = this.#merges): Row {
    const row = new Row(this, number, this.#keys, undefined, merges);
    rows.set(number, row);
    if (rows === this.#rows) this.#lastRow = Math.max(this.#lastRow, number);
    return row;
  }

  getCell(addressOrRow: string, column?: number | string): Cell<Owner>;
  /** A numeric row without a column always throws before a cell is allocated. */
  getCell(row: number, column?: undefined): never;
  getCell(addressOrRow: number | string, column?: number | string): Cell<Owner>;
  getCell(address: string | number, column?: number | string): Cell {
    const { row, col } = this.#coordinates(address, column);
    return this.getRow(row).getCell(col);
  }

  /** @internal Includes blank entries with formatting, without filling gaps. */
  allocatedRows(): Row[] {
    this.#prepareRowView?.();
    return [...this.#rows.values()].sort((a, b) => a.number - b.number);
  }

  /** Sort the rows of a range by one or more of its columns, in the order of Excel.
   * Only the cells of the range move, with their formats, notes and links. */
  sortRows(
    range: string,
    keys: RowSortKey | readonly RowSortKey[],
    options?: RowSortOptions | null,
  ): void {
    const request = sortRequest(range, keys, options, (column) => this.#columnNumber(column));
    this.#checkSort(request.range);
    const publish = stageRowSort(this, request);
    publish();
  }

  #checkSort(range: Range): void {
    const refuse = (reason: string) => new Error(`Cannot sort ${range.range}: ${reason}`);
    if (this.#prepareRowView) throw refuse('a row edit reads its values');
    if (this.#activeFills) throw refuse('a formula fill is in progress');
    if (!this.#closeReason && range.top <= this.#committedThrough)
      throw refuse(`row ${Math.min(range.bottom, this.#committedThrough)} has been committed`);
    this.#checkOpen(range.top);
    const [merge] = this.#merges.find(range);
    if (merge) throw refuse(`unmerge ${merge.range} first`);
    const array = this.#releasedArrays.find((area) => area.intersects(range));
    if (array) throw refuse(`the array formula in ${array.tl} covers ${array.range}`);
  }

  #checkMergeLimit(remaining: number, merges = this.#merges): void {
    for (const range of merges.keys()) {
      const first = Math.max(range.top, this.#committedThrough + 1);
      if (first > range.bottom) continue;
      remaining -=
        (range.bottom - first + 1) * (range.right - range.left + 1) - Number(first === range.top);
      if (remaining < 0) throw new RangeError('Merged cell limit exceeded');
    }
  }

  eachRow(visit: RowVisitor): void;
  eachRow(options: RowIterationOptions, visit: RowVisitor): void;
  eachRow(options: RowIterationOptions | RowVisitor, callback?: RowVisitor): void {
    this.#prepareRowView?.();
    const visit = typeof options === 'function' ? options : callback!;
    // As in ExcelJS, any false value means no options.
    const { includeEmpty, maxMergedCells = defaultCellLimit } =
      typeof options === 'function' ? {} : options || {};
    if (!Number.isSafeInteger(maxMergedCells) || maxMergedCells < 0)
      throw new RangeError('Invalid merged cell limit');
    if (this.#closed) return;
    if (includeEmpty) {
      let merges = this.#merges;
      let revision = merges.revision;
      this.#checkMergeLimit(maxMergedCells);
      const last = this.rowCount;
      for (let n = this.#committedThrough + 1; n <= last && !this.#closed; n++) {
        if (n <= this.#committedThrough) continue;
        if (merges !== this.#merges || revision !== merges.revision) {
          this.#checkMergeLimit(maxMergedCells);
          merges = this.#merges;
          revision = merges.revision;
        }
        visit(this.getRow(n), n);
      }
      return;
    }
    // Sparse iteration follows the original collection. Explicit empty walks
    // above use getRow on the current model for each requested coordinate.
    const rows = this.#rows;
    const merges = this.#merges;
    const coverage = () => {
      this.#checkMergeLimit(maxMergedCells, merges);
      return followerCoverage(merges.keys(), 'row').spans;
    };
    for (const n of rows.positions(coverage, merges, this.#committedThrough)) {
      if (this.#closed) break;
      if (n <= this.#committedThrough) continue;
      const row = rows.get(n) ?? this.#createRow(n, rows, merges);
      if (row.hasValues) visit(row, n);
    }
  }
}
