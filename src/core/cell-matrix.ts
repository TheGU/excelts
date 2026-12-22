import { checkColumn, columnLabel, MAX_COLUMNS } from './address.js';
import { matrixView } from './matrix-view.js';
import type { DefinedNames, NamedAddress } from './defined-names.js';
import type { Range, Location } from './range.js';
import type { Worksheet } from './worksheet.js';

type Point = { sheetName: string; row: number; col: number };
type Input = string | Point;
type Visitor = (cell: MatrixAddress, row: number, col: number) => void;
type Entry = { sheet: Worksheet; range: Range };
type MatrixRow = (MatrixAddress | undefined)[];
type MatrixSheet = (MatrixRow | undefined)[];
// Distinguish library views from caller-supplied arrays even across workbooks.
const parents = new WeakMap<
  MatrixSheet | MatrixRow,
  { matrix: CellMatrix; sheet: Worksheet; row?: number }
>();

export interface MatrixAddress extends NamedAddress {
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

// Traverse horizontal bands. Adjacent disjoint rectangles may share rows.
function visitRanges(sheetName: string, ranges: Range[], visit: (cell: MatrixAddress) => void) {
  const cuts = [...new Set(ranges.flatMap((r) => [r.top, r.bottom + 1]))].sort((a, b) => a - b);
  const ordered = ranges.slice().sort((a, b) => a.left - b.left);
  for (let i = 1; i < cuts.length; i++) {
    const start = cuts[i - 1]!,
      end = cuts[i]!;
    const active = ordered.filter((r) => r.top <= start && r.bottom >= start);
    if (!active.length) continue;
    for (let row = start; row < end; row++)
      for (const area of active)
        for (let col = area.left; col <= area.right; col++) visit(address(sheetName, row, col));
  }
}

/** Live view of one name. Point reads and writes never materialize worksheet cells. */
export class CellMatrix {
  /** @internal */
  constructor(
    private readonly owner: DefinedNames,
    private readonly name: string,
    private readonly resolve: (input: Input) => Entry,
    private readonly entries: () => readonly Entry[],
  ) {}

  /** @internal */
  ranges(): string[] {
    return this.owner.getRanges(this.name).ranges;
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
  addCellEx(input: Input | (Location & { sheetName: string })): void {
    this.owner.addEx(input, this.name);
  }
  removeCellEx(input: Input): void {
    this.owner.removeEx(this.#point(input), this.name);
  }
  getCell(input: string): MatrixAddress {
    return this.getCellEx(input);
  }
  getCellAt(sheetName: string, row: number, col: number): MatrixAddress {
    return this.getCellEx({ sheetName, row, col });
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
    const p = this.#point(input);
    if (create) this.owner.addEx(p, this.name);
    else if (
      !this.entries().some((e) => e.sheet.name === p.sheetName && e.range.contains(p.row, p.col))
    )
      return undefined;
    return address(p.sheetName, p.row, p.col);
  }
  spliceRows(sheetName: string, start: number, remove: number, insert: number): void {
    this.owner.spliceNames(sheetName, 'row', start, remove, insert, this.name);
  }
  spliceColumns(sheetName: string, start: number, remove: number, insert: number): void {
    this.owner.spliceNames(sheetName, 'column', start, remove, insert, this.name);
  }
  forEachInSheet(sheetName: string, visit: Visitor): void {
    const ranges = this.entries()
      .filter((entry) => entry.sheet.name === sheetName)
      .map((entry) => entry.range);
    visitRanges(sheetName, ranges, (cell) => visit(cell, cell.row, cell.col));
  }
  forEach(visit: Visitor): void {
    const groups = new Map<string, Range[]>();
    for (const { sheet, range } of this.entries()) {
      const group = groups.get(sheet.name) ?? [];
      group.push(range);
      groups.set(sheet.name, group);
    }
    for (const [name, ranges] of groups)
      visitRanges(name, ranges, (cell) => visit(cell, cell.row, cell.col));
  }
  map<T>(visit: (cell: MatrixAddress) => T): T[] {
    const result: T[] = [];
    this.forEach((cell) => result.push(visit(cell)));
    return result;
  }
  readonly #grids = new WeakMap<Worksheet, MatrixSheet>();

  #extent(sheet: Worksheet, row?: number): number {
    let length = 0;
    for (const entry of this.entries()) {
      if (entry.sheet !== sheet) continue;
      const { top, bottom, right } = entry.range;
      if (row === undefined) length = Math.max(length, bottom + 1);
      else if (top <= row && row <= bottom) length = Math.max(length, right + 1);
    }
    return length;
  }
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
    const expected = address(sheet.name, row, col);
    if (
      !value ||
      typeof value !== 'object' ||
      value.sheetName !== sheet.name ||
      value.row !== row ||
      value.col !== col ||
      (value.address !== undefined && value.address !== expected.address) ||
      (value.$col$row !== undefined && value.$col$row !== expected.$col$row)
    )
      throw new RangeError('Mismatched matrix address');
    this.owner.addEx(point, this.name);
  }
  #rowView(sheet: Worksheet, row: number): MatrixRow {
    const view = matrixView<MatrixAddress>(
      () => this.#extent(sheet, row),
      (col) =>
        this.entries().some((e) => e.sheet === sheet && e.range.contains(row, col))
          ? address(sheet.name, row, col)
          : undefined,
      {
        indices: () => this.#columns(sheet, row),
        resize: (length) => {
          if (!Number.isInteger(length) || length < 0 || length > MAX_COLUMNS + 1)
            throw new RangeError('Invalid matrix row length');
          if (length <= MAX_COLUMNS && length < this.#extent(sheet, row))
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
        },
        write: (col, value) => this.#edit(sheet, row, col, value),
      },
    );
    parents.set(view, { matrix: this, sheet, row });
    return view;
  }
  findSheet(input: Input, create = false): MatrixSheet | undefined {
    const { sheet } = this.#single(input);
    const existing = this.#grids.get(sheet);
    if (existing) return existing;
    if (!create && !this.#extent(sheet)) return undefined;
    // An indexed walk of a whole column must not retain a million row arrays.
    const grid = matrixView(
      () => this.#extent(sheet),
      (row) => (this.#extent(sheet, row) ? this.#rowView(sheet, row) : undefined),
    );
    this.#grids.set(sheet, grid);
    parents.set(grid, { matrix: this, sheet });
    return grid;
  }
  findSheetRow(grid: MatrixSheet | undefined, input: Input, create = false): MatrixRow | undefined {
    if (!grid) {
      if (create) throw new TypeError('A matrix sheet is required');
      return undefined;
    }
    const { sheet, range } = this.#single(input);
    const row = range.top;
    const parent = parents.get(grid);
    if (parent && (parent.matrix !== this || parent.sheet !== sheet || parent.row !== undefined))
      throw new RangeError('Mismatched matrix sheet');
    const found = grid[row];
    if (!found && !create) return undefined;
    if (!parent) return found ?? (grid[row] = []);
    // Retain rows explicitly requested through the helper, including empty ones.
    return (grid[row] = found ?? this.#rowView(sheet, row));
  }
  findRowCell(row: MatrixRow | undefined, input: Input, create = false): MatrixAddress | undefined {
    if (!row) {
      if (create) throw new TypeError('A matrix row is required');
      return undefined;
    }
    const { sheet, range } = this.#single(input);
    const parent = parents.get(row);
    if (parent && (parent.matrix !== this || parent.sheet !== sheet || parent.row !== range.top))
      throw new RangeError('Mismatched matrix row');
    const col = range.left;
    const found = row[col];
    if (found || !create) return found;
    const cell = this.getCellEx(input);
    // Never mask a live coordinate with a stale own property.
    return parent ? row[col] : (row[col] = cell);
  }
}
