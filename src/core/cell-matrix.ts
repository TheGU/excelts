import { columnLabel } from './address.js';
import type { DefinedNames, NamedAddress } from './defined-names.js';
import type { Range, Location } from './range.js';
import type { Worksheet } from './worksheet.js';

type Point = { sheetName: string; row: number; col: number };
type Input = string | Point;
type Visitor = (cell: MatrixAddress, row: number, col: number) => void;
type Entry = { sheet: Worksheet; range: Range };
type MatrixRow = (MatrixAddress | undefined)[];
type MatrixSheet = (MatrixRow | undefined)[];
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

// Low-level array access is one-based. Resolve only the requested row or column.
function sparse<T>(last: number, lookup: (index: number) => T | undefined): (T | undefined)[] {
  const target: (T | undefined)[] = [];
  target.length = last + 1;
  const index = (key: string | symbol) =>
    typeof key === 'string' && /^[1-9]\d{0,6}$/.test(key) ? Number(key) : 0;
  return new Proxy(target, {
    get(array, key, receiver) {
      const n = index(key);
      return n && n <= last && !Object.hasOwn(array, key)
        ? lookup(n)
        : Reflect.get(array, key, receiver);
    },
    has(array, key) {
      if (Reflect.has(array, key)) return true;
      const n = index(key);
      return n > 0 && n <= last && lookup(n) !== undefined;
    },
  });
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

  #point(input: Input): Point {
    const { sheet, range } = this.resolve(input);
    if (range.count !== 1) throw new RangeError('Expected a single matrix address');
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
  findSheet(input: Input, create = false): MatrixSheet | undefined {
    const { sheetName } = this.#point(input);
    const ranges = this.entries()
      .filter((e) => e.sheet.name === sheetName)
      .map((e) => e.range);
    if (!ranges.length && !create) return undefined;
    const last = ranges.reduce((max, r) => Math.max(max, r.bottom), 0);
    return sparse(last, (row) => {
      const matches = ranges.filter((r) => r.top <= row && r.bottom >= row);
      if (!matches.length) return undefined;
      const right = matches.reduce((max, r) => Math.max(max, r.right), 0);
      return sparse(right, (col) =>
        matches.some((r) => r.left <= col && r.right >= col)
          ? address(sheetName, row, col)
          : undefined,
      );
    });
  }
  findSheetRow(sheet: MatrixSheet, input: Input, create = false): MatrixRow | undefined {
    const { row } = this.#point(input);
    const found = sheet[row];
    if (!found && !create) return undefined;
    return (sheet[row] = found ?? []);
  }
  findRowCell(row: MatrixRow, input: Input, create = false): MatrixAddress | undefined {
    const p = this.#point(input);
    return row[p.col] ?? (create ? (row[p.col] = this.getCellEx(p)) : undefined);
  }
}
