import { StyleValidation, type Editable } from './field-editor.js';
import { readOnlyView } from './collection-view.js';
import { copyColor, hasStyle, retainedFormatId, styleKeys } from './style.js';
import { adapt } from '../promise.js';
import {
  worksheetModel,
  applyWorksheetModel,
  checkTableNames,
  checkWorksheetId,
  worksheetAssignment,
  type WorksheetModel,
  type WorksheetModelAssignment,
} from './worksheet-model.js';
import { Range as Dimensions, mergeRange } from './dimensions.js';
import { checkedSheetName, sheetNameOrDefault } from './sheet-name.js';
import { placement, type ImageRange, type ImagePosition, type ImagePlacement } from './image.js';
import { Table, type TableProperties } from './table.js';
import {
  protectSheet,
  protectionSettings,
  type WorksheetProtection,
  type SheetProtection,
} from './protection.js';
import {
  captureConditionalFormatting,
  conditionalGroup,
  type ConditionalFormattingOptions,
} from './conditional-formatting.js';
import { checkSplice } from './splice.js';
import { ClearedCells } from './cleared-cells.js';
import { DataValidations } from './validation.js';
import { pageSetup, type PageSetup, type RowBreak } from './page-setup.js';
import type { HeaderFooter } from './header-footer.js';
import { filterRange, restoreFilterCriteria, type AutoFilter } from './filter.js';
import { prepareSheetProperties, sheetProperties, type WorksheetProperties } from './properties.js';
import type { WorkbookBase } from '../workbook.js';
import { normalizeViews, type WorksheetView } from './views.js';
import {
  assignCellValue,
  isFormulaFollower,
  isFormulaMaster,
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
import { checkColumn, checkRow, columnNumber, MAX_COLUMNS, parseAddress } from './address.js';
import type { Cell } from './cell.js';
import { Column, type ColumnDefinition } from './column.js';
import { prepareColumnSplice } from './column-splice.js';
import { Row, type RowValues, type RowInput } from './row.js';

export type WorksheetState = 'visible' | 'hidden' | 'veryHidden';
function checkState(state: WorksheetState): void {
  if (!['visible', 'hidden', 'veryHidden'].includes(state))
    throw new RangeError('Invalid worksheet state');
}

export interface RowIterationOptions {
  includeEmpty?: boolean;
  /** Maximum merged followers on all remaining rows. Defaults to 250,000. */
  maxMergedCells?: number;
}
interface MergeEdit {
  axis: 'row' | 'column';
  onlyRow: number | undefined;
  after: number;
  delta: number;
  removed: ReadonlySet<Range>;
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

function shiftedRange(range: Range, axis: 'row' | 'column', delta: number) {
  return axis === 'row' ? range.offset(delta, 0) : range.offset(0, delta);
}

export class Worksheet<Owner extends WorkbookBase = WorkbookBase> {
  #committedThrough = 0;
  #activeFills = 0;
  #prepareRowView: (() => void) | undefined;
  #closed = false;
  /** @internal The next write must exclude all previously released positions. */
  get firstPendingRow(): number {
    return this.#committedThrough + 1;
  }
  /** @internal */
  releaseThrough(number: number): void {
    this.#rows.delete(number);
    this.#committedThrough = number;
  }
  /** @internal */
  closeRows(): void {
    this.#closed = true;
  }
  #checkOpen(number: number): void {
    if (this.#closed || number <= this.#committedThrough)
      throw new Error('Worksheet or row already committed');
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
  readonly #media: SheetImage[] = [];
  addImage(imageId: number, range: string | ImageRange | ImagePosition): void {
    this.workbook.checkImage(imageId);
    this.#media.push(placement(this, imageId, range));
  }
  getImages(): ImagePlacement[] {
    return this.#media.filter((entry) => entry.type === 'image');
  }
  addBackgroundImage(imageId: number): void {
    this.workbook.checkImage(imageId);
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
    return this.#media.values();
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
  #registry: Readonly<Record<string, Table>> | undefined;
  get tables(): Readonly<Record<string, Table>> {
    return (this.#registry ??= readOnlyView(this.#tables));
  }
  addTable<T extends readonly (readonly unknown[])[]>(
    options: TableProperties & { rows: DynamicArray<T, unknown[]> },
  ): Table;
  addTable(options: TableProperties<CellValue>): Table;
  addTable(options: TableProperties): Table {
    const table = new Table(this, options);
    table.initialize(false);
    this.#tables[table.metadata.name] = table;
    return table;
  }
  /** @internal */
  importTable(options: TableProperties): void {
    const table = new Table(this, options);
    table.initialize(true);
    this.#tables[table.metadata.name] = table;
  }
  /** @internal */
  checkTable(
    current: Table,
    name: string,
    displayName: string,
    range: Range,
    importing: boolean,
  ): void {
    if (this.mergedRanges.some((merge) => merge.intersects(range)))
      throw new RangeError('Table overlaps merged cells');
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
    return Object.values(this.#tables);
  }
  removeTable(name: string): void {
    const table = this.getTable(name);
    if (table) {
      table.detach();
      delete this.#tables[name];
    }
  }

  #protection: SheetProtection | null = null;
  #protectionVersion = 0;
  #protecting: { work: Promise<SheetProtection | null>; held: boolean } | undefined;
  get sheetProtection(): SheetProtection | null {
    return this.#protection;
  }
  protect(password: string, options: Partial<WorksheetProtection> = {}): Promise<void> {
    return adapt(this.#protect(password, options));
  }
  async #protect(password: string, options: Partial<WorksheetProtection>): Promise<void> {
    // A rejected request must not cancel a valid operation already in progress.
    if (typeof password !== 'string') throw new TypeError('Expected a worksheet password');
    const settings = protectionSettings(options);
    const version = ++this.#protectionVersion;
    const request = { held: false };
    // A writer waiting for this hash still needs it after a later request.
    const current = () => request.held || this.#protectionVersion === version;
    const work = protectSheet(password, settings, current).then((next) => {
      if (this.#protectionVersion === version) this.#protection = next;
      return next;
    });
    this.#protecting = Object.assign(request, { work });
    try {
      await work;
    } finally {
      if (this.#protecting === request) this.#protecting = undefined;
    }
  }
  /** @internal The newest password hash while WebCrypto is still computing it.
   * ExcelJS hashes synchronously, so writers wait for this before encoding. */
  holdProtection(): Promise<SheetProtection | null> | undefined {
    if (this.#protecting) this.#protecting.held = true;
    return this.#protecting?.work;
  }
  unprotect(): void {
    this.#protectionVersion++;
    this.#protecting = undefined;
    this.#protection = null;
  }
  /** @internal Prevalidated metadata from an imported worksheet. */
  loadProtection(value: SheetProtection): void {
    this.#protection = value;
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
  /** @deprecated Use properties.tabColor. */
  get tabColor() {
    return this.#properties.tabColor;
  }
  set tabColor(value: WorksheetProperties['tabColor']) {
    if (value === undefined) delete this.#properties.tabColor;
    else {
      copyColor(value);
      this.#properties.tabColor = value;
    }
  }
  get properties() {
    return this.#properties;
  }
  set properties(value: WorksheetProperties) {
    this.#properties = value;
  }
  /** @internal */
  get propertiesForExport(): WorksheetProperties {
    return sheetProperties(this.#properties);
  }
  get rowBreaks() {
    return this.#breaks;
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
    const range = value === undefined ? undefined : filterRange(value);
    this.#filter = typeof value === 'string' ? range : value;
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
    this.replaceViews(views);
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

  #name: string;
  #state: WorksheetState = 'visible';
  readonly #book: Owner;

  constructor(
    workbook: Owner,
    readonly id: number,
    name: string,
    properties?: Partial<WorksheetProperties>,
  ) {
    this.#properties = prepareSheetProperties(properties).live;
    this.#book = workbook;
    this.#name = checkedSheetName(name);
    Object.freeze(this);
  }

  get model(): WorksheetModel {
    return worksheetModel(this);
  }
  set model(input: WorksheetModelAssignment) {
    const source = structuredClone(input);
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
    const next = checkedSheetName(sheetNameOrDefault(name, this.id));
    if (next === this.#name) return next;
    const key = next.toLowerCase();
    // Document sheets include their own name in the duplicate check.
    // A streaming sheet may change casing, but cannot shadow another tab.
    for (const sheet of this.workbook.registeredWorksheets) {
      if (sheet === this && this.#commitHandler) continue;
      if (sheet.name.toLowerCase() === key) throw new Error('Duplicate worksheet name');
    }
    return next;
  }
  get state(): WorksheetState {
    return this.#state;
  }
  set state(state: WorksheetState) {
    checkState(state);
    this.#state = state;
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

  getColumn(column: number | string): Column {
    const number =
      typeof column === 'number' ? column : (this.#keys.get(column) ?? columnNumber(column));
    checkColumn(number);
    this.#extendColumns(number);
    this.#definedThrough = Math.max(this.#definedThrough, number);
    return this.#columns[number - 1]!;
  }

  set columns(definitions: readonly ColumnDefinition[]) {
    this.#setColumns(definitions, true);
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
  ) {
    if (definitions.length > MAX_COLUMNS) throw new RangeError('Too many columns');
    const keys = new Map<string, number>();
    const headers: string[][] = [];
    const columns = Array.from(definitions, (definition, index) => {
      const { column, lines } = Column.prepare(this, index + 1, definition);
      headers.push(lines);
      if (bindings === undefined && column.key !== undefined) {
        if (keys.has(column.key)) throw new RangeError('Duplicate column key');
        keys.set(column.key, column.number);
      }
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
    // Existing rows resolve keys through this same map, even after reconfiguration.
    this.#columns = columns;
    this.#columnView = undefined;
    this.#definedThrough = this.#seenThrough = columns.length;
    this.#keys.clear();
    for (const [key, col] of keys) this.#keys.set(key, col);
    if (applyHeaders) columns.forEach((column, index) => column.applyHeader(headers[index]!));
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
    if (key !== undefined) {
      const existing = this.getColumnKey(key);
      if (existing && existing !== column) throw new RangeError('Duplicate column key');
    }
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
        pending.push(assignCellValue(makeValue(!pending.length, result)));
      }
    }
    let index = 0;
    for (let row = top; row <= bottom; row++) {
      for (let col = left; col <= right; col++) this.getCell(row, col).value = pending[index++]!;
    }
  }

  // The next callback can read every preceding result. Each nested fill
  // owns its own undo log. Non-callback inputs still validate in full first.
  #fillCallbacks(range: Range, valueAt: (row: number, col: number) => CellValue) {
    this.#checkOpen(range.top);
    const undo: Array<() => void> = [];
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

  *#existingCells(range: Range): Generator<Cell> {
    for (const row of this.#rows.values()) {
      if (row.number < range.top || row.number > range.bottom) continue;
      for (const cell of row.allocatedCells()) {
        if (range.contains(cell.row, cell.col)) yield cell;
      }
    }
  }

  mergeCells(...args: RangeArguments): void {
    this.#merge(mergeRange(args), true);
  }

  mergeCellsWithoutStyle(...args: RangeArguments): void {
    this.#merge(mergeRange(args), false);
  }

  #canMergeFollower(cell: Cell, shareStyle: boolean): boolean {
    if (cell.type !== ValueType.Null) return false;
    if (!shareStyle) return true;
    if (cell.note !== undefined) return false;
    const style = cell.styleSnapshot;
    if (!hasStyle(style)) return true;
    // Unmerge restores the current row and column defaults. Only replace
    // those same components, never an independently edited lookalike.
    const row = this.#rows.get(cell.row)!;
    const column = this.existingColumn(cell.col);
    const id = retainedFormatId(style);
    if (id !== undefined) {
      const defaults = row.styleSnapshot;
      if (defaults.numFmt !== undefined) return false;
      const inherited =
        retainedFormatId(defaults) ?? (column && retainedFormatId(column.styleSnapshot));
      if (id !== inherited) return false;
    }
    return styleKeys.every((key) =>
      key === 'numFmt' && id !== undefined ? true : cell[key] === (row[key] ?? column?.[key]),
    );
  }

  #merge(range: Range, shareStyle: boolean): void {
    for (const table of this.getTables())
      if (table.range.intersects(range)) throw new Error('Merge overlaps table');
    for (const existing of this.#merges.keys()) {
      if (existing.intersects(range)) throw new Error('Overlapping merged ranges');
    }
    // Validate first, then connect only allocated cells. Future cells link on access.
    const cells = [...this.#existingCells(range)];
    for (const cell of cells) {
      if (cell.isMerged) throw new Error('Overlapping merged cells');
      if (
        (cell.row !== range.top || cell.col !== range.left) &&
        !this.#canMergeFollower(cell, shareStyle)
      )
        throw new Error('Merge would discard cell content or formatting');
    }
    const anchor = this.getCell(range.top, range.left);
    this.#merges.set(range, anchor);
    this.#observeColumn(range.right);
    anchor.setAnchor(range.count === 1 ? 'single' : anchor, shareStyle);
    for (const cell of cells) if (cell !== anchor) cell.setAnchor(anchor);
    this.#lastRow = Math.max(this.#lastRow, range.bottom);
  }

  unMergeCells(...args: RangeArguments): void {
    const target = mergeRange(args);
    for (const range of this.#merges.keys()) {
      if (!range.intersects(target)) continue;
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
  *implicitColumnEditors(column: number) {
    for (const [range, anchor] of this.#merges) {
      if (column < range.left || column > range.right) continue;
      const editor = anchor.mergeStyleEditor;
      if (!editor) continue;
      let row = Math.max(this.firstPendingRow, range.top + Number(column === range.left));
      while (row <= range.bottom && this.#rows.get(row)?.storedCell(column)) row++;
      if (row <= range.bottom) yield editor;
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

  findRows(start: number, length: number): Row[] {
    checkRow(start);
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

  getRows(start: number, length: number): Row[] | undefined {
    checkRow(start);
    if (!Number.isInteger(length)) throw new RangeError('Row count must be an integer');
    if (length < 1) return undefined;
    checkRow(start + length - 1);
    return Array.from({ length }, (_, index) => this.getRow(start + index));
  }

  findRow(row: number): Row | undefined {
    return this.#lookupRow(row);
  }

  // A missed cell lookup must not materialize a row just because another
  // column on that row belongs to a merge.
  #lookupRow(row: number, column?: number): Row | undefined {
    this.#prepareRowView?.();
    const current = this.#rows.get(row);
    if (current || row <= this.#committedThrough || !Number.isInteger(row)) return current;
    if (column === undefined ? this.#cleared.width(row) : this.#cleared.contains(row, column))
      return this.#createRow(row);
    for (const range of this.#merges.keys()) {
      if (row < range.top || row > range.bottom) continue;
      if (column === undefined || (range.left <= column && column <= range.right))
        return this.#createRow(row);
    }
    return undefined;
  }

  getRow(row: number): Row {
    checkRow(row);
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
    const { mergeEdit } = this.#checkGridEdit('column', start, count, insert.length, row.number);
    if (mergeEdit && this.findRow(row.number) !== row) throw new Error('Detached row');
    const pending = row.prepareSplice(start, count, insert, true);
    const cleared = this.clearedPositions(row)?.spliceColumns(
      start,
      count,
      insert.length,
      row.number,
    );
    if (mergeEdit) {
      const merges = new Map<Range, Cell>();
      this.#stageMerges(mergeEdit, merges, (cell) =>
        pending.cells.get(cell.col + mergeEdit.delta)!,
      );
      this.#publishMerges(merges);
    }
    pending.publish();
    if (cleared) this.#cleared = cleared;
    this.observeCells(row, row.allocatedWidth);
  }

  // Stage table edits and check grouped references before editing cells.
  #checkGridEdit(
    axis: 'row' | 'column',
    start: number,
    remove: number,
    insert: number,
    onlyRow?: number,
  ) {
    if (this.#commitHandler && (this.#closed || this.#committedThrough))
      throw new Error('Cannot splice after row commit');
    // An equal-size replacement leaves every coordinate past its end in
    // place. A size change can also move any later reference on this axis.
    const end = remove === insert ? start + remove - 1 : Infinity;
    const touched = (range: Range) =>
      (onlyRow === undefined || (range.top <= onlyRow && range.bottom >= onlyRow)) &&
      (axis === 'column'
        ? range.right >= start && range.left <= end
        : range.bottom >= start && range.top <= end);
    const after = start + remove;
    // A row-local splice can only move or remove a group on that single row.
    const groupAction = (range: Range) => {
      if (!touched(range)) return 'keep';
      if (onlyRow !== undefined && range.top !== range.bottom) return 'split';
      const first = axis === 'row' ? range.top : range.left;
      if (first >= after) return 'move';
      const last = axis === 'row' ? range.bottom : range.right;
      return first >= start && last < after ? 'remove' : 'split';
    };
    const tableEdits: (() => void)[] = [];
    // A committed rename keeps the original registry key until reload.
    for (const [key, table] of Object.entries(this.#tables)) {
      const range = table.range;
      const action = groupAction(range);
      if (action === 'keep') continue;
      if (onlyRow !== undefined || action === 'split')
        throw new Error('Cannot splice through a table');
      if (action === 'remove') {
        table.checkRemoval();
        tableEdits.push(() => this.removeTable(key));
      } else tableEdits.push(table.prepareShift(shiftedRange(range, axis, insert - remove)));
    }
    let mergeEdit: MergeEdit | undefined;
    const removed = new Set<Range>();
    for (const range of this.#merges.keys()) {
      const action = groupAction(range);
      if (action === 'keep') continue;
      if (action === 'split') throw new Error('Unmerge cells before moving a merged range');
      if (action === 'remove') removed.add(range);
      mergeEdit ??= { axis, onlyRow, after, delta: insert - remove, removed };
    }
    const checkGroup = (range: Range) => {
      const action = groupAction(range);
      if (action === 'split') throw new Error('Cannot splice through a formula group');
      // Array followers can be absent, so check even the unallocated corner.
      if (action === 'move') shiftedRange(range, axis, insert - remove);
      // Validate origins and links even for cells about to be removed.
      return action !== 'keep';
    };
    for (const row of this.#rows.values())
      for (const cell of row.allocatedCells()) {
        if (cell.hasMergeLinks && touched(Range.parse(cell.address)))
          throw new Error('Unmerge cells before moving a linked cell');
        if (cell.type !== ValueType.Formula) continue;
        const value = cell.value;
        if (!value || typeof value !== 'object') continue;
        if (isFormulaFollower(value)) {
          const point = parseAddress(value.sharedFormula);
          // An ordinary master has no declared range. Its links must each
          // travel by the same delta, including across sparse gaps.
          if (!checkGroup(Range.fromCorners(point.row, point.col, cell.row, cell.col))) continue;
          const { ref } = this.checkedFormulaMaster(cell, value.sharedFormula);
          if (ref && !Range.parse(ref).containsEx(cell))
            throw new Error('Shared formula outside its declared range');
        } else if (isFormulaMaster(value) && value.ref) {
          const range = Range.parse(value.ref);
          const affected = checkGroup(range);
          if (range.tl !== cell.address && (affected || touched(Range.parse(cell.address))))
            throw new Error('Invalid formula group origin');
        }
      }
    return { mergeEdit, tableEdits };
  }

  insertRow<T>(pos: number, value: ImportedRow<T>, style?: string): Row;
  insertRow(pos: number, value: RowInput, style?: string): Row;
  insertRow(pos: number, value: RowInput, style = 'n'): Row {
    return this.insertRows(pos, [value], style)[0]!;
  }

  insertRows<T extends readonly unknown[]>(
    pos: number,
    values: ImportedRows<T>,
    style?: string,
  ): Row[];
  insertRows(pos: number, values: readonly RowInput[], style?: string): Row[];
  insertRows(pos: number, values: readonly RowInput[], style = 'n'): Row[] {
    return this.#editRows(pos, 0, values, style);
  }

  spliceRows<T extends (readonly unknown[])[]>(
    start: number,
    count: number,
    ...insert: DynamicArray<T, unknown[]>
  ): void;
  spliceRows(start: number, count: number, ...insert: RowInput[]): void;
  spliceRows(start: number, count: number, ...insert: RowInput[]): void {
    this.#editRows(start, count, insert, 'n');
  }

  duplicateRow(rowNum: number, count = 1, insert = false): void {
    checkRow(rowNum);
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
    // Reuse one sparse row for plain values. Only the grouped records need
    // different coordinates in each copy, before the staged rows go live.
    const grouped = new Map<number, CellValue>();
    const extensions = new Map<Cell, () => void>();
    values.forEach((value, col) => {
      if (!value || typeof value !== 'object') return;
      if (isFormulaFollower(value)) {
        const cell = source.findCell(col);
        if (!cell || cell.master !== cell) throw new Error('Invalid shared formula follower');
        const { origin, ref } = this.checkedFormulaMaster(cell, value.sharedFormula);
        if (ref) {
          const range = Range.parse(ref);
          if (range.tl !== origin.address || range.bottom !== rowNum || !range.containsEx(cell))
            throw new Error('Cannot duplicate a row containing partially grouped cells');
          if (origin.row < rowNum && !extensions.has(origin)) {
            const expanded = new Range(range.top, range.left, rowNum + count, range.right);
            extensions.set(origin, origin.prepareSharedExtension(expanded));
          }
        }
        // Followers of an earlier row stay linked to that master. The document
        // writer already infers the bounds of undeclared groups from their links.
        if (origin.row < rowNum) return;
      } else if (isFormulaMaster(value) && value.ref) {
        const range = Range.parse(value.ref);
        if (range.top !== rowNum || range.left !== col || range.bottom !== rowNum)
          throw new Error('Cannot duplicate a row containing partially grouped cells');
      } else return;
      grouped.set(col, value);
      delete values[col];
    });
    const copyStyles = source.duplicationStyles();
    this.#editRows(
      rowNum + 1,
      insert ? 0 : count,
      Array<RowInput>(count).fill(values),
      'n',
      (target) => {
        for (const [col, value] of grouped)
          target.getCell(col).value = offsetFormulaGroup(value, target.number - rowNum, 0);
        copyStyles(target);
      },
    );
    // All table, merge, style and name checks have succeeded. These assignments
    // cannot fail and the masters are above the edited rows.
    for (const apply of extensions.values()) apply();
  }

  #formatSource(number: number): Row | undefined {
    const row = this.#rows.get(number);
    if (row || number <= this.#committedThrough) return row;
    // The bottom of a merge can be the preceding row without a stored handle.
    for (const range of this.#merges.keys()) {
      if (range.bottom === number)
        return new Row(this, number, this.#keys, undefined, this.#merges);
    }
    return undefined;
  }

  // Staged rows start with an empty registry. Otherwise a destination inside
  // an old merge would forward its writes to a live master before validation.
  #stageMerges(edit: MergeEdit, staged: Map<Range, Cell>, moved: (source: Cell) => Cell) {
    const { axis, onlyRow, after, delta, removed } = edit;
    for (const [range, anchor] of this.#merges) {
      if (removed.has(range)) continue;
      if (
        !delta ||
        (onlyRow !== undefined && range.top !== onlyRow) ||
        (axis === 'row' ? range.top : range.left) < after
      ) {
        staged.set(range, anchor);
        continue;
      }
      const shifted = shiftedRange(range, axis, delta);
      const next = moved(anchor);
      next.relocateMerge(anchor, next);
      staged.set(shifted, next);
    }
    // With no shift, later cells are live handles and must stay untouched.
    if (!delta) return;
    // Unallocated followers resolve against the new rectangle on demand.
    for (const row of this.#rows.values()) {
      if (onlyRow !== undefined && row.number !== onlyRow) continue;
      if (axis === 'row' && row.number < after) continue;
      for (const cell of row.allocatedCells()) {
        if (axis === 'column' && cell.col < after) continue;
        if (cell.master !== cell) moved(cell).relocateMerge(cell, moved(cell.master));
      }
    }
  }

  #publishMerges(merges: Map<Range, Cell>) {
    this.#merges.clear();
    for (const [range, anchor] of merges) {
      this.#merges.set(range, anchor);
      this.#observeColumn(range.right);
    }
  }

  #readInsertedRows(
    start: number,
    values: readonly RowInput[],
    delta: number,
    pending: Map<number, Row>,
    merges: MergeMap,
    cleared: ClearedCells,
  ): Row[] {
    const added: Row[] = [];
    const size = values.length;
    if (!size) return added;
    const grid = this.#rows;
    const originalMerges = this.#merges;
    const originalCleared = this.#cleared;
    const last = this.#lastRow;
    const discardLast = delta < 0 && start === last;
    const parent = this.#prepareRowView;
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
        Row.stage(this, start + i, this.#keys, values[i], merges, stage);
      return added;
    } finally {
      this.#prepareRowView = parent;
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
    duplicate?: (target: Row) => void,
  ): Row[] {
    checkSplice('row', start, count, values.length);
    if (!count && !values.length) return [];
    const { mergeEdit, tableEdits } = this.#checkGridEdit('row', start, count, values.length);
    const delta = values.length - count;
    const merges = mergeEdit ? new MergeMap() : this.#merges;
    const styles = new StyleValidation();
    const pending = new Map<number, Row>();
    for (const [number, row] of this.#rows) {
      if (number < start) continue;
      if (number >= start + count) {
        checkRow(number + delta);
        pending.set(number + delta, delta ? row.relocated(number + delta, merges, styles) : row);
      }
    }
    if (mergeEdit)
      this.#stageMerges(mergeEdit, merges, (cell) =>
        pending.get(cell.row + delta)!.getCell(cell.col),
      );
    const grid = this.#rows;
    const cleared = this.#cleared.spliceRows(start, count, values.length);
    const added = this.#readInsertedRows(start, values, delta, pending, merges, cleared);
    // A getter assigned a new model. All staged rows belong to the old one.
    if (grid !== this.#rows) return added;
    if (duplicate) added.forEach(duplicate);
    const previous = style.startsWith('i') ? this.#formatSource(start - 1) : undefined;
    const original = style.startsWith('o');
    const mode = style.endsWith('+') ? 'all' : 'populated';
    // Validate the range movement before i+ can allocate source cells.
    this.workbook.definedNames.splice(this, 'row', start, count, added.length);
    if (previous || original)
      for (const row of added) {
        const source = original ? pending.get(row.number + delta) : previous;
        if (source) row.copyFormatting(source, mode);
      }
    if (mergeEdit) {
      this.#publishMerges(merges);
      for (const row of added) row.useMerges(this.#merges);
      for (const row of pending.values()) row.useMerges(this.#merges);
    }
    this.#cleared = cleared;
    for (const n of this.#rows.keys()) if (n >= start) this.#rows.delete(n);
    for (const row of added) {
      this.#rows.set(row.number, row);
      this.observeCells(row, row.allocatedWidth);
    }
    for (const [n, row] of pending) this.#rows.set(n, row);
    for (const apply of tableEdits) apply();
    this.#recountRows();
    return added;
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
    const { mergeEdit, tableEdits } = this.#checkGridEdit('column', start, count, insert.length);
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
    const pending = new Map<number, ReturnType<Row['prepareSplice']>>();
    for (const [number, row] of rows) {
      pending.set(
        number,
        row.prepareSplice(
          start,
          count,
          insert.map((values) => values[number - 1]),
          false,
          styles,
        ),
      );
    }
    const merges = mergeEdit ? new Map<Range, Cell>() : undefined;
    if (mergeEdit && merges)
      this.#stageMerges(mergeEdit, merges, (cell) =>
        pending.get(cell.row)!.cells.get(cell.col + delta)!,
      );
    const cleared = this.#cleared.spliceColumns(start, count, insert.length);
    this.workbook.definedNames.splice(this, 'column', start, count, insert.length);
    this.#cleared = cleared;
    // The published handles stay at their positions. Extend the same array
    // so an existing read-only view sees the newly reached columns.
    for (let i = this.#columns.length; i < layout.columns.length; i++)
      this.#columns.push(layout.columns[i]!);
    this.#definedThrough = this.#columns.length;
    this.#seenThrough = this.#definedThrough;
    layout.publish();
    if (merges) this.#publishMerges(merges);
    for (const edit of pending.values()) edit.publish();
    for (const apply of tableEdits) apply();
    for (const [n, row] of rows) {
      this.#rows.set(n, row);
      this.#lastRow = Math.max(n, this.#lastRow);
    }
    // A removed rectangle may have extended beyond the last allocated row.
    if (mergeEdit?.removed.size) this.#recountRows();
  }

  addRows<T extends readonly unknown[]>(values: ImportedRows<T>, style?: string): Row[];
  addRows(values: readonly RowInput[], style?: string): Row[];
  addRows(values: readonly RowInput[], style = 'n'): Row[] {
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
    const { includeEmpty, maxMergedCells = 250_000 } = typeof options === 'function' ? {} : options;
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
