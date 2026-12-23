import {
  type Address,
  type RowLookup,
  type QualifiedPoint,
  addressCoordinates,
  checkColumn,
  checkRow,
  columnLabel,
  MAX_COLUMNS,
  MAX_ROWS,
} from './address.js';
import { MatrixTemplate, templates } from './matrix-template.js';
import { matrixView, registryView } from './matrix-view.js';
import type { MatrixShape } from './matrix-shape.js';
import type { NameRegistry, NamedAddress } from './defined-names.js';
import type { Range, Location } from './range.js';
import type { DynamicArray } from './value.js';
import type { Worksheet } from './worksheet.js';

type Point = { sheetName: string; row: number; col: number };
type PointInput = string | QualifiedPoint;
type Bounds = Location & { sheetName?: string };
type Input = PointInput | Bounds;
type SheetLookup = Input | { sheetName: string };
type RowInput = string | RowLookup | Bounds;
type Visitor = (cell: MatrixAddress, row: number, col: number) => void;
type Entry = { sheet: Worksheet; range: Range };
type AddressRow = (Address | undefined)[];
type AddressSheet = (AddressRow | undefined)[];
type MatrixRow = (MatrixAddress | undefined)[];
type MatrixSheet = (MatrixRow | undefined)[];
// Distinguish library views from caller-supplied arrays even across workbooks.
const parents = new WeakMap<unknown[], { matrix: CellMatrix; sheet: Worksheet; row?: number }>();

export interface MatrixAddress extends NamedAddress {
  [field: string]: unknown;
  readonly $col$row: string;
}

function address(sheetName: string, row: number, col: number): MatrixAddress {
  const letter = columnLabel(col);
  return Object.freeze({
    sheetName,
    row,
    col,
    address: letter + row,
    $col$row: '$' + letter + '$' + row,
  });
}

function completeAddress(point: Address | QualifiedPoint): point is Address {
  return 'address' in point && '$col$row' in point;
}

function checkAddress(sheet: Worksheet, row: number, col: number, value: MatrixAddress) {
  if (!value || typeof value !== 'object') throw new RangeError('Mismatched matrix address');
  const { sheetName, row: r, col: c, address: relative, $col$row: absolute } = value;
  const expected = address(sheet.name, row, col);
  if (
    sheetName !== sheet.name ||
    r !== row ||
    c !== col ||
    (relative !== undefined && relative !== expected.address) ||
    (absolute !== undefined && absolute !== expected.$col$row)
  )
    throw new RangeError('Mismatched matrix address');
}

function rowContents(sheet: Worksheet, row: number, value: MatrixRow) {
  const length = value.length;
  if (!Number.isInteger(length) || length < 0 || length > MAX_COLUMNS + 1)
    throw new RangeError('Invalid matrix row length');
  const runs: { left: number; right: number }[] = [];
  for (let col = 0; col < length; col++) {
    if (!Object.hasOwn(value, col)) continue;
    const cell = value[col];
    if (cell === undefined) continue;
    checkColumn(col);
    checkAddress(sheet, row, col, cell);
    const last = runs.at(-1);
    if (last && last.right === col - 1) last.right = col;
    else runs.push({ left: col, right: col });
  }
  return { length, runs };
}

// Object key order puts numeric sheet names before ordinary names.
export function orderedSheets(
  members: ReadonlyMap<Worksheet, MatrixShape> | undefined,
): Worksheet[] {
  return Object.values(
    Object.fromEntries(Array.from(members?.keys() ?? [], (sheet) => [sheet.name, sheet])),
  );
}

// Like nested Array.forEach, fix the sheet height at entry and the width
// of each row when reached. After an edit resume beyond the last coordinate.
// Traverse bands of rectangles so gaps never require cell or row allocation.
function visitRanges(
  shape: MatrixShape,
  current: () => readonly Range[],
  visit: (row: number, col: number) => void,
) {
  let ranges = current();
  const lastRow = shape.length - 1;
  let row = 1,
    after = 0,
    lastCol = 0;
  restart: while (row <= lastRow) {
    const cuts = [...new Set(ranges.flatMap((r) => [r.top, r.bottom + 1]))].sort((a, b) => a - b);
    const ordered = [...ranges].sort((a, b) => a.left - b.left);
    for (let i = 1; i < cuts.length; i++) {
      const start = Math.max(row, cuts[i - 1]!);
      const end = Math.min(lastRow + 1, cuts[i]!);
      if (start >= end) continue;
      const active = ordered.filter((r) => r.top <= start && r.bottom >= start);
      if (!active.length) continue;
      if (row < start) after = 0;
      for (row = start; row < end; row++, after = 0) {
        if (!after) lastCol = (shape.width(row) ?? 0) - 1;
        for (const area of active) {
          const right = Math.min(area.right, lastCol);
          for (let col = Math.max(after + 1, area.left); col <= right; col++) {
            visit(row, col);
            const updated = current();
            if (updated !== ranges) {
              ranges = updated;
              after = col;
              continue restart;
            }
          }
        }
      }
    }
    break;
  }
}

/** Live view of one name. Point reads and writes never materialize worksheet cells. */
export class CellMatrix {
  /** @internal */
  constructor(
    private readonly owner: NameRegistry,
    private readonly name: string,
    private readonly resolve: (input: Input) => Entry,
    private readonly entries: () => readonly Entry[],
    private readonly members: () => ReadonlyMap<Worksheet, MatrixShape> | undefined,
    private readonly register: (sheet: Worksheet) => void,
  ) {}

  get template(): Record<string, unknown> | undefined {
    return templates.get(this)?.source;
  }
  set template(value: Record<string, unknown> | undefined) {
    if (value !== undefined && (!value || typeof value !== 'object' || Array.isArray(value)))
      throw new TypeError('Expected a matrix template record');
    let metadata = templates.get(this);
    if (!metadata) {
      metadata = new MatrixTemplate();
      templates.set(this, metadata);
    }
    metadata.source = value;
  }
  #address(sheet: Worksheet, row: number, col: number): MatrixAddress {
    return templates.get(this)?.get(sheet, row, col) ?? address(sheet.name, row, col);
  }

  #sheetViews: Readonly<Record<string, MatrixSheet>> | undefined;
  get sheets(): Readonly<Record<string, MatrixSheet>> {
    return (this.#sheetViews ??= registryView(
      () => orderedSheets(this.members()).map((sheet) => sheet.name),
      (name) => this.#member(name) !== undefined,
      (name) => {
        const sheet = this.#member(name);
        return sheet && this.#grid(sheet);
      },
    ));
  }
  #member(name: string) {
    for (const sheet of this.members()?.keys() ?? []) if (sheet.name === name) return sheet;
    return undefined;
  }
  /** @internal */
  rangeRecord() {
    return this.owner.getRanges(this.name);
  }
  /** @internal */
  ranges(): string[] {
    return this.rangeRecord().ranges;
  }

  #single(input: Input): Entry {
    const entry = this.resolve(input);
    if (entry.range.count !== 1) throw new RangeError('Expected a single matrix address');
    return entry;
  }
  #point(input: Input): Point {
    const { sheet, range } = this.#single(input);
    return { sheetName: sheet.name, row: range.top, col: range.left };
  }
  addCell(input: string): void {
    this.addCellEx(input);
  }
  addCellEx(input: Input): void {
    this.owner.addEx(input, this.name, 'matrix');
  }
  removeCellEx(input: Input): void {
    this.owner.removeEx(this.#point(input), this.name);
  }
  getCell(input: string): MatrixAddress {
    return this.getCellEx(input);
  }
  getCellAt(sheetName: string, row: number, col: number): MatrixAddress {
    // ExcelJS uses this route to fill rectangles without applying a template.
    this.owner.addEx(
      { sheetName, top: row, bottom: row, left: col, right: col },
      this.name,
      'matrix',
    );
    return this.findCellAt(sheetName, row, col)!;
  }
  getCellEx(input: Input): MatrixAddress {
    return this.findCellEx(input, true)!;
  }
  findCell(input: string): MatrixAddress | undefined {
    return this.findCellEx(input, false);
  }
  findCellAt(sheetName: string, row: number, col: number): MatrixAddress | undefined {
    return this.findCellEx({ sheetName, row, col }, false);
  }
  findCellEx(input: Input, create = false): MatrixAddress | undefined {
    const {
      sheet,
      range: { top: row, left: col },
    } = this.#single(input);
    if (create) this.owner.addEx({ sheetName: sheet.name, worksheet: sheet, row, col }, this.name);
    else if (!this.entries().some((e) => e.sheet === sheet && e.range.contains(row, col)))
      return undefined;
    return this.#address(sheet, row, col);
  }
  spliceRows(sheetName: string, start: number, remove: number, insert: number): void {
    this.owner.spliceNames(sheetName, 'row', start, remove, insert, this.name);
  }
  spliceColumns(sheetName: string, start: number, remove: number, insert: number): void {
    this.owner.spliceNames(sheetName, 'column', start, remove, insert, this.name);
  }
  #walk(sheets: Worksheet[], visit: Visitor) {
    let snapshot: readonly Entry[] | undefined;
    const groups = new Map<Worksheet, Range[]>();
    const empty: readonly Range[] = [];
    for (const sheet of sheets) {
      const shape = this.members()?.get(sheet);
      if (!shape) continue;
      visitRanges(
        shape,
        () => {
          const entries = this.entries();
          if (entries !== snapshot) {
            groups.clear();
            for (const item of entries) {
              const ranges = groups.get(item.sheet) ?? [];
              ranges.push(item.range);
              groups.set(item.sheet, ranges);
            }
            snapshot = entries;
          }
          return groups.get(sheet) ?? empty;
        },
        (row, col) => visit(this.#address(sheet, row, col), row, col),
      );
    }
  }
  forEachInSheet(sheetName: string, visit: Visitor): void {
    const sheet = this.#member(sheetName);
    if (sheet) this.#walk([sheet], visit);
  }
  forEach(visit: Visitor): void {
    this.#walk(orderedSheets(this.members()), visit);
  }
  map<T>(visit: (cell: MatrixAddress) => T): T[] {
    const result: T[] = [];
    this.forEach((cell) => result.push(visit(cell)));
    return result;
  }
  readonly #grids = new WeakMap<Worksheet, { grid: MatrixSheet; rows: Map<number, MatrixRow> }>();

  #columns(sheet: Worksheet, row: number): number[] {
    const columns: number[] = [];
    for (const entry of this.entries()) {
      const { top, bottom, left, right } = entry.range;
      if (entry.sheet !== sheet || row < top || row > bottom) continue;
      for (let col = left; col <= right; col++) columns.push(col);
    }
    return columns.sort((a, b) => a - b);
  }
  #edit(sheet: Worksheet, row: number, col: number, value: MatrixAddress | undefined) {
    checkColumn(col);
    // Resolve by identity so an old row cannot edit a replacement worksheet.
    const point = { worksheet: sheet, sheetName: sheet.name, row, col };
    if (value === undefined) {
      this.owner.removeEx(point, this.name);
      return;
    }
    checkAddress(sheet, row, col, value);
    this.owner.addEx(point, this.name);
  }
  #rowView(sheet: Worksheet, row: number): MatrixRow {
    const extent = () => this.members()?.get(sheet)?.width(row) ?? 0;
    const view = matrixView<MatrixAddress>(
      extent,
      (col) =>
        this.entries().some((e) => e.sheet === sheet && e.range.contains(row, col))
          ? this.#address(sheet, row, col)
          : undefined,
      {
        indices: () => this.#columns(sheet, row),
        resize: (length) => {
          if (!Number.isInteger(length) || length < 0 || length > MAX_COLUMNS + 1)
            throw new RangeError('Invalid matrix row length');
          if (length && !this.members()?.has(sheet)) throw new RangeError('Detached matrix sheet');
          if (length <= MAX_COLUMNS && length < extent())
            this.owner.removeEx(
              {
                worksheet: sheet,
                sheetName: sheet.name,
                top: row,
                bottom: row,
                left: Math.max(1, length),
                right: MAX_COLUMNS,
              },
              this.name,
            );
          this.members()?.get(sheet)?.setRow(row, length);
        },
        reverse: (last) => {
          for (const entry of this.entries()) {
            const { top, bottom, left, right } = entry.range;
            if (
              entry.sheet === sheet &&
              top <= row &&
              row <= bottom &&
              (left !== last / 2 || right !== last / 2)
            )
              throw new RangeError('Mismatched matrix address');
          }
        },
        copyWithin: (target, source, count) => {
          if (
            this.entries().some(
              ({ sheet: owner, range }) =>
                owner === sheet &&
                range.top <= row &&
                row <= range.bottom &&
                range.left < source + count &&
                source <= range.right,
            )
          )
            throw new RangeError('Mismatched matrix address');
          const left = Math.max(1, target);
          const right = target + count - 1;
          if (left <= right)
            this.owner.removeEx(
              { worksheet: sheet, sheetName: sheet.name, top: row, bottom: row, left, right },
              this.name,
            );
        },
        fill: (left, right, value) => {
          if (value === undefined) {
            this.owner.removeEx(
              { worksheet: sheet, sheetName: sheet.name, top: row, bottom: row, left, right },
              this.name,
            );
          } else {
            if (left !== right) throw new RangeError('Mismatched matrix address');
            this.#edit(sheet, row, left, value);
          }
        },
        write: (col, value) => this.#edit(sheet, row, col, value),
        splice: (start, remove, values) => {
          const width = extent() + values.length - remove;
          if (width > MAX_COLUMNS + 1) throw new RangeError('Invalid matrix row length');
          const columns: number[] = [];
          for (const [index, value] of values.entries()) {
            if (value === undefined) continue;
            const col = start + index;
            checkColumn(col);
            checkAddress(sheet, row, col, value);
            columns.push(col);
          }
          this.owner.spliceMatrixRow(this.name, sheet, row, start, remove, values.length, columns);
          this.members()?.get(sheet)?.setRow(row, width);
        },
      },
    );
    parents.set(view, { matrix: this, sheet, row });
    return view;
  }
  #clearRows(sheet: Worksheet, top: number, bottom: number) {
    this.owner.removeEx(
      { worksheet: sheet, sheetName: sheet.name, top, bottom, left: 1, right: MAX_COLUMNS },
      this.name,
    );
  }
  #replaceRows(
    sheet: Worksheet,
    rows: Map<number, MatrixRow>,
    start: number,
    values: readonly unknown[],
    remove = values.length,
  ) {
    const shift = values.length !== remove;
    if (shift) {
      checkRow(start);
      const length = this.members()?.get(sheet)?.length ?? 0;
      if (length + values.length - remove > MAX_ROWS + 1)
        throw new RangeError('Invalid matrix sheet length');
    }
    // Resolve every input, including getters on sparse rows, before changing
    // any membership. An input may itself be a view of the affected grid.
    const changes = [];
    for (const [index, value] of values.entries()) {
      const row = start + index;
      checkRow(row);
      if (value === undefined) {
        changes.push({ row, runs: [], length: undefined });
        continue;
      }
      if (!Array.isArray(value)) throw new RangeError('Invalid matrix row');
      const source = parents.get(value);
      if (!shift && source?.matrix === this && source.sheet === sheet && source.row === row)
        continue;
      changes.push({ row, ...rowContents(sheet, row, value) });
    }
    this.owner.replaceMatrixRows(
      this.name,
      sheet,
      changes,
      shift ? { start, remove, insert: values.length } : undefined,
    );
    if (shift) for (const row of rows.keys()) if (row >= start) rows.delete(row);
    const shape = this.members()?.get(sheet);
    for (const { row, length } of changes) {
      shape?.setRow(row, length);
      if (length === undefined) rows.delete(row);
      else rows.set(row, this.#rowView(sheet, row));
    }
  }
  findSheet(input: SheetLookup, create = false): MatrixSheet | undefined {
    // Only a sheet is needed. Validate any supplied location before creating
    // its grid, without expanding rectangles into individual addresses.
    let sheet: Worksheet;
    if (typeof input === 'string' || 'top' in input || 'row' in input) {
      sheet = this.resolve(input).sheet;
    } else {
      if (
        'left' in input ||
        'right' in input ||
        'bottom' in input ||
        'col' in input ||
        'address' in input ||
        '$col$row' in input
      )
        throw new RangeError('Incomplete matrix location');
      sheet = this.owner.resolveSheet(input.sheetName);
    }
    if (create) this.register(sheet);
    else if (!this.members()?.has(sheet)) return undefined;
    return this.#grid(sheet);
  }
  #grid(sheet: Worksheet): MatrixSheet {
    const existing = this.#grids.get(sheet);
    if (existing) return existing.grid;
    // An indexed walk of a whole column must not retain a million row arrays.
    const rows = new Map<number, MatrixRow>();
    const shape = () => this.members()?.get(sheet);
    const grid = matrixView<MatrixRow>(
      () => shape()?.length ?? 0,
      (row) =>
        shape()?.width(row) === undefined
          ? undefined
          : (rows.get(row) ?? this.#rowView(sheet, row)),
      {
        indices: () => shape()?.rows() ?? [],
        snapshot: (row) => {
          const width = shape()?.width(row);
          if (width === undefined) return;
          const removed: MatrixRow = new Array(width);
          for (const col of this.#columns(sheet, row))
            removed[col] = this.#address(sheet, row, col);
          return removed;
        },
        resize: (length) => {
          if (!Number.isInteger(length) || length < 0 || length > MAX_ROWS + 1)
            throw new RangeError('Invalid matrix sheet length');
          if (length && !shape()) throw new RangeError('Detached matrix sheet');
          if (length <= MAX_ROWS && length < (shape()?.length ?? 0))
            this.#clearRows(sheet, Math.max(1, length), MAX_ROWS);
          shape()?.resize(length);
          for (const row of rows.keys()) if (row >= length) rows.delete(row);
        },
        reverse: (last) => {
          for (const entry of this.entries()) {
            const { top, bottom } = entry.range;
            if (entry.sheet === sheet && (top !== last / 2 || bottom !== last / 2))
              throw new RangeError('Mismatched matrix address');
          }
          shape()?.reverseRows(last);
          for (const row of rows.keys()) if (row !== last / 2) rows.delete(row);
        },
        copyWithin: (target, source, count) => {
          const current = shape();
          if (!current) throw new RangeError('Detached matrix sheet');
          if (!target && current.width(source) !== undefined)
            throw new RangeError('Matrix indices start at one');
          if (
            this.entries().some(
              ({ sheet: owner, range }) =>
                owner === sheet && range.top < source + count && source <= range.bottom,
            )
          )
            throw new RangeError('Mismatched matrix address');
          const top = Math.max(1, target);
          const bottom = target + count - 1;
          if (top > bottom) return;
          this.#clearRows(sheet, top, bottom);
          current.copyRows(target, source, count);
          for (const row of rows.keys()) if (top <= row && row <= bottom) rows.delete(row);
        },
        fill: (top, bottom, value) => {
          if (value !== undefined && top === bottom) {
            this.#replaceRows(sheet, rows, top, [value]);
            return;
          }
          // A row with points cannot match two different row numbers.
          // A blank row of any valid width can be repeated as one band.
          let width: number | undefined;
          if (value !== undefined) {
            if (!Array.isArray(value)) throw new RangeError('Invalid matrix row');
            const { length, runs } = rowContents(sheet, top, value);
            if (runs.length) throw new RangeError('Mismatched matrix address');
            width = length;
          }
          this.#clearRows(sheet, top, bottom);
          shape()?.fillRows(top, bottom, width);
          for (const row of rows.keys()) if (top <= row && row <= bottom) rows.delete(row);
        },
        write: (row, value) => this.#replaceRows(sheet, rows, row, [value]),
        splice: (start, remove, values) => this.#replaceRows(sheet, rows, start, values, remove),
      },
    );
    this.#grids.set(sheet, { grid, rows });
    parents.set(grid, { matrix: this, sheet });
    return grid;
  }
  findSheetRow(
    grid: MatrixSheet | undefined,
    input: RowInput,
    create?: boolean,
  ): MatrixRow | undefined;
  findSheetRow(
    grid: AddressSheet | undefined,
    input: RowInput,
    create?: boolean,
  ): AddressRow | undefined;
  findSheetRow(
    grid: AddressSheet | undefined,
    input: RowInput,
    create = false,
  ): AddressRow | undefined {
    if (!grid) {
      if (create) throw new TypeError('A matrix sheet is required');
      return undefined;
    }
    const point = typeof input === 'string' ? this.#point(input) : input;
    // Location omits the row field in the ExcelJS declaration. A forwarded
    // record must actually supply it, including for caller-owned arrays.
    if (!('row' in point)) throw new RangeError('Invalid matrix coordinate');
    const { row, col } = addressCoordinates(point, true);
    const parent = parents.get(grid);
    // Ordinary arrays have no worksheet owner, even when the caller
    // supplies a complete address from a different workbook.
    if (!parent) return grid[row] ?? (create ? (grid[row] = []) : undefined);
    const sheetName = point.sheetName ?? parent.sheet.name;
    const { sheet } = this.#single({ sheetName, row, col });
    if (parent.matrix !== this || parent.sheet !== sheet || parent.row !== undefined)
      throw new RangeError('Mismatched matrix sheet');
    const live = this.#grids.get(sheet)!;
    const found = live.grid[row];
    if (!found && !create) return undefined;
    // Retain rows explicitly requested through the helper, including empty ones.
    if (!found) this.members()?.get(sheet)?.setRow(row, 0);
    const result = found ?? this.#rowView(sheet, row);
    live.rows.set(row, result);
    return result;
  }
  findRowCell(
    row: MatrixRow | undefined,
    input: PointInput,
    create?: boolean,
  ): MatrixAddress | undefined;
  // Any caller-owned row can be read. Creation needs a slot that can hold
  // an address, and a pre-existing value keeps its original type.
  findRowCell<T>(row: T[], input: Address, create?: false): T | undefined;
  findRowCell<T extends unknown[]>(
    row: DynamicArray<T, Address>,
    input: Address,
    create?: boolean,
  ): T[number] | undefined;
  findRowCell(row: AddressRow | undefined, input: Address, create?: boolean): Address | undefined;
  findRowCell(row: unknown[] | undefined, input: PointInput | Address, create = false): unknown {
    if (!row) {
      if (create) throw new TypeError('A matrix row is required');
      return undefined;
    }
    const parent = parents.get(row);
    const point = typeof input === 'string' ? this.#point(input) : input;
    const { row: r, col, expected } = addressCoordinates(point);
    if (parent) {
      const sheetName = point.sheetName ?? parent.sheet.name;
      const position = { sheetName, row: r, col };
      const { sheet } = this.#single(position);
      if (parent.matrix !== this || parent.sheet !== sheet || parent.row !== r)
        throw new RangeError('Mismatched matrix row');
      const found = row[col];
      if (found || !create) return found;
      return this.getCellEx(position);
    }

    // A caller-owned array has no relationship to workbook names. Reuse a
    // complete address or fill in missing text for a numeric point.
    const found = row[col];
    if (found) return found;
    if (!create) return undefined;
    const value = completeAddress(point)
      ? point
      : { ...point, address: expected + r, $col$row: '$' + expected + '$' + r };
    const template = templates.get(this)?.copy();
    return (row[col] = template ? { ...template, ...value } : value);
  }
}
