import { checkColumn, checkRow, columnLabel, MAX_COLUMNS, MAX_ROWS } from './address.js';
import { MatrixTemplate, templates } from './matrix-template.js';
import { matrixView, registryView } from './matrix-view.js';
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

function checkAddress(sheet: Worksheet, row: number, col: number, value: MatrixAddress) {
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
}

// Object key order puts numeric sheet names before ordinary names.
export function orderedSheets(members: ReadonlySet<Worksheet> | undefined): Worksheet[] {
  return Object.values(
    Object.fromEntries(Array.from(members ?? [], (sheet) => [sheet.name, sheet])),
  );
}

// Like nested Array.forEach, fix the sheet height at entry and the width
// of each row when reached. After an edit resume beyond the last coordinate.
// Traverse bands of rectangles so gaps never require cell or row allocation.
function visitRanges(current: () => readonly Range[], visit: (row: number, col: number) => void) {
  let ranges = current();
  const lastRow = ranges.reduce((last, r) => Math.max(last, r.bottom), 0);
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
        if (!after) lastCol = active.at(-1)!.right;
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
    private readonly owner: DefinedNames,
    private readonly name: string,
    private readonly resolve: (input: Input) => Entry,
    private readonly entries: () => readonly Entry[],
    private readonly members: () => ReadonlySet<Worksheet> | undefined,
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
    for (const sheet of this.members() ?? []) if (sheet.name === name) return sheet;
    return undefined;
  }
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
    // ExcelJS uses this route to fill rectangles without applying a template.
    this.owner.addEx({ sheetName, top: row, bottom: row, left: col, right: col }, this.name);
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
      visitRanges(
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
    checkAddress(sheet, row, col, value);
    this.owner.addEx(point, this.name);
  }
  #rowView(sheet: Worksheet, row: number): MatrixRow {
    const view = matrixView<MatrixAddress>(
      () => this.#extent(sheet, row),
      (col) =>
        this.entries().some((e) => e.sheet === sheet && e.range.contains(row, col))
          ? this.#address(sheet, row, col)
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
  // Different column intervals may occupy the same row. Merge their row
  // spans as we enumerate, without walking or retaining the cells inside.
  *#rows(sheet: Worksheet, retained: Map<number, MatrixRow>) {
    const spans: { top: number; bottom: number }[] = [];
    for (const entry of this.entries()) if (entry.sheet === sheet) spans.push(entry.range);
    for (const row of retained.keys()) spans.push({ top: row, bottom: row });
    spans.sort((a, b) => a.top - b.top);
    let next = 1;
    for (const { top, bottom } of spans) {
      next = Math.max(next, top);
      while (next <= bottom) yield next++;
    }
  }
  #clearRows(sheet: Worksheet, top: number, bottom: number) {
    this.owner.removeEx(
      { worksheet: sheet, sheetName: sheet.name, top, bottom, left: 1, right: MAX_COLUMNS },
      this.name,
    );
  }
  #replaceRow(
    sheet: Worksheet,
    rows: Map<number, MatrixRow>,
    row: number,
    value: MatrixRow | undefined,
  ) {
    checkRow(row);
    if (value === undefined) {
      this.#clearRows(sheet, row, row);
      rows.delete(row);
      return;
    }
    if (!Array.isArray(value)) throw new RangeError('Invalid matrix row');
    const source = parents.get(value);
    if (source?.matrix === this && source.sheet === sheet && source.row === row) return;
    // Validate and snapshot runs before removing anything. The source may
    // itself be a live view of the row being replaced.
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
    this.#clearRows(sheet, row, row);
    for (const { left, right } of runs)
      this.owner.addEx(
        { worksheet: sheet, sheetName: sheet.name, top: row, bottom: row, left, right },
        this.name,
      );
    const replacement = this.#rowView(sheet, row);
    replacement.length = length;
    rows.set(row, replacement);
  }
  findSheet(input: Input, create = false): MatrixSheet | undefined {
    const { sheet } = this.#single(input);
    if (create) this.register(sheet);
    else if (!this.members()?.has(sheet)) return undefined;
    return this.#grid(sheet);
  }
  #grid(sheet: Worksheet): MatrixSheet {
    const existing = this.#grids.get(sheet);
    if (existing) return existing.grid;
    // An indexed walk of a whole column must not retain a million row arrays.
    const rows = new Map<number, MatrixRow>();
    const grid = matrixView<MatrixRow>(
      () => this.#extent(sheet),
      (row) => rows.get(row) ?? (this.#extent(sheet, row) ? this.#rowView(sheet, row) : undefined),
      {
        indices: () => this.#rows(sheet, rows),
        resize: (length) => {
          if (!Number.isInteger(length) || length < 0 || length > MAX_ROWS + 1)
            throw new RangeError('Invalid matrix sheet length');
          if (length <= MAX_ROWS && length < this.#extent(sheet))
            this.#clearRows(sheet, Math.max(1, length), MAX_ROWS);
          for (const row of rows.keys()) if (row >= length) rows.delete(row);
        },
        write: (row, value) => this.#replaceRow(sheet, rows, row, value),
      },
    );
    this.#grids.set(sheet, { grid, rows });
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
    this.#grids.get(sheet)!.rows.set(row, found ?? this.#rowView(sheet, row));
    return grid[row];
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
