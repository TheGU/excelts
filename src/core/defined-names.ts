import { checkText } from './value.js';
import { checkName } from './defined-name.js';
import { MatrixShape } from './matrix-shape.js';
import { registryView } from './matrix-view.js';
import { templates } from './matrix-template.js';
import { CellMatrix, orderedSheets } from './cell-matrix.js';
import { checkSplice, spliceRange } from './splice.js';
import { addressCoordinates, columnLabel, checkRow, type QualifiedPoint } from './address.js';
import { Range, type Location } from './range.js';
import { namedRectangles, subtract } from './regions.js';
import type { Cell } from './cell.js';
import type { Worksheet } from './worksheet.js';

export interface DefinedNamesRanges {
  name: string;
  ranges: string[];
}
export type DefinedNamesModel = DefinedNamesRanges[];
interface NameAttributes {
  hidden?: boolean;
  comment?: string;
}

export interface DefinedNameConstant extends NameAttributes {
  name: string;
  value: string | number | boolean;
}

function attributesOf({ hidden, comment }: NameAttributes): NameAttributes {
  if (hidden !== undefined && typeof hidden !== 'boolean')
    throw new TypeError('Invalid name visibility');
  if (comment !== undefined) checkText(comment);
  return {
    ...(hidden !== undefined && { hidden }),
    ...(comment !== undefined && { comment }),
  };
}

export interface NamedAddress {
  sheetName: string;
  row: number;
  col: number;
  address: string;
}
type Input =
  | Cell
  | string
  | (Location & { sheetName: string; worksheet?: Worksheet })
  | (QualifiedPoint & { worksheet?: Worksheet });
interface Entry {
  sheet: Worksheet;
  range: Range;
}

function label(name: string): string {
  return /^[a-z0-9_]+$/i.test(name) ? name : "'" + name.replaceAll("'", "''") + "'";
}
// Coalesce only rectangles with a shared full edge. An L-shaped set remains disjoint.
function join(a: Range, b: Range): Range | undefined {
  if (
    a.left === b.left &&
    a.right === b.right &&
    (a.bottom + 1 === b.top || b.bottom + 1 === a.top)
  )
    return new Range(Math.min(a.top, b.top), a.left, Math.max(a.bottom, b.bottom), a.right);
  if (
    a.top === b.top &&
    a.bottom === b.bottom &&
    (a.right + 1 === b.left || b.right + 1 === a.left)
  )
    return new Range(a.top, Math.min(a.left, b.left), a.bottom, Math.max(a.right, b.right));
  return undefined;
}

// Every matrix and registry view belongs to exactly one set of definitions.
// Replacing a workbook model leaves retained views on their original set.
/** @internal */
export class NameRegistry {
  #entries = new Map<string, Entry[]>();
  #constants = new Map<string, DefinedNameConstant>();
  #checkRangeName(name: string) {
    checkName(name);
    if (this.#constants.has(name)) throw new RangeError('Name already defines a constant');
  }
  get constants(): DefinedNameConstant[] | undefined {
    if (!this.#constants.size) return undefined;
    return Array.from(this.#constants.values(), (record) => ({ ...record }));
  }
  restoreConstants(records: DefinedNameConstant[] | undefined) {
    if (records !== undefined && !Array.isArray(records))
      throw new TypeError('Expected defined name constants');
    const constants = new Map<string, DefinedNameConstant>();
    for (const record of records ?? []) {
      const { name, value } = record;
      checkName(name);
      if (constants.has(name) || this.#members.has(name))
        throw new RangeError('Duplicate defined name');
      if (typeof value === 'string') checkText(value);
      else if (typeof value !== 'boolean' && !Number.isFinite(value))
        throw new TypeError('Invalid defined name constant');
      constants.set(name, { name, value, ...attributesOf(record) });
    }
    this.#constants = constants;
  }

  // A matrix and its sheet grids survive removal of the last point, but
  // empty grids do not create defined-name records in the exported model.
  #members = new Map<string, Map<Worksheet, MatrixShape>>();
  #registry: Readonly<Record<string, CellMatrix>> | undefined;
  get matrixMap(): Readonly<Record<string, CellMatrix>> {
    return (this.#registry ??= registryView(
      () => this.#members.keys(),
      (name) => this.#members.has(name),
      (name) => (this.#members.has(name) ? this.getMatrix(name) : undefined),
    ));
  }
  #register(name: string, sheet?: Worksheet) {
    let members = this.#members.get(name);
    if (!members) {
      members = new Map();
      this.#members.set(name, members);
    }
    if (sheet && !members.has(sheet)) members.set(sheet, new MatrixShape());
    return members;
  }
  constructor(
    readonly sheets: ReadonlyMap<number, Worksheet>,
    model: DefinedNamesModel,
  ) {
    if (!Array.isArray(model)) throw new TypeError('Expected a defined names array');
    for (const { name, ranges } of model) {
      this.#checkRangeName(name);
      if (!Array.isArray(ranges)) throw new TypeError('Expected a defined ranges array');
      // A repeated key keeps its first position but replaces the previous matrix.
      this.#members.set(name, new Map());
      this.#entries.delete(name);
      for (const address of ranges) this.addEx(address, name);
    }
  }

  #resolve(input: Input, targets = this.sheets): Entry {
    let sheetName: string | undefined, range: Range;
    if (typeof input === 'string') {
      const separator = input.lastIndexOf('!');
      if (separator <= 0) throw new RangeError('A sheet-qualified reference is required');
      sheetName = input.slice(0, separator);
      if (sheetName.startsWith("'") && sheetName.endsWith("'"))
        sheetName = sheetName.slice(1, -1).replaceAll("''", "'");
      range = Range.parse(input.slice(separator + 1));
    } else {
      if ('top' in input) {
        range = new Range(input.top, input.left, input.bottom, input.right);
      } else {
        const { row, col } = addressCoordinates(input);
        range = new Range(row, col, row, col);
      }
      const { worksheet } = input;
      if (worksheet) {
        if (this.sheets.get(worksheet.id) !== worksheet) throw new RangeError('Detached worksheet');
        return { sheet: worksheet, range };
      }
      sheetName = input.sheetName;
    }
    return { sheet: this.resolveSheet(sheetName, targets), range };
  }

  resolveSheet(sheetName: string | undefined, targets = this.sheets): Worksheet {
    if (typeof sheetName !== 'string')
      throw new RangeError('A sheet-qualified reference is required');
    const key = sheetName.toLowerCase();
    for (const sheet of targets.values()) if (sheet.name.toLowerCase() === key) return sheet;
    throw new RangeError('Unknown worksheet in defined name');
  }

  addEx(input: Input, name: string, source: 'names' | 'matrix' = 'names'): void {
    this.#checkRangeName(name);
    const entry = this.#resolve(input);
    // DefinedNames applies the template to every new address. Matrix
    // rectangle methods bypass it, even for an explicit A1:A1 rectangle.
    const rectangle =
      typeof input === 'string'
        ? input.slice(input.lastIndexOf('!') + 1).includes(':')
        : 'top' in input;
    this.#insert(name, entry, source === 'names' || !rectangle);
  }
  #insert(name: string, { sheet, range }: Entry, applyTemplate: boolean) {
    const current = this.#entries.get(name) ?? [];
    let pending = [range];
    for (const item of current) {
      if (item.sheet === sheet && item.range.intersects(range))
        pending = pending.flatMap((piece) => subtract(piece, item.range));
      if (!pending.length) return;
    }
    if (applyTemplate) {
      const metadata = this.#metadata(name);
      if (range.count === 1) metadata?.prepare(sheet, range.top, range.left)?.();
      else metadata?.addRanges(sheet, pending);
    }
    // Active matrix walks detect a membership change by the list identity.
    const entries = current.slice();
    for (let next of pending) {
      let changed = true;
      while (changed) {
        changed = false;
        for (const [i, item] of entries.entries()) {
          if (item.sheet !== sheet) continue;
          const merged = join(next, item.range);
          if (!merged) continue;
          entries.splice(i, 1);
          next = merged;
          changed = true;
          break;
        }
      }
      entries.push({ sheet, range: next });
    }
    this.#entries.set(name, entries);
    this.#register(name, sheet).get(sheet)!.include(range);
  }
  /** @internal Reject ambiguous overlapping definitions before editing. */
  importRange(address: string, name: string, targets = this.sheets): void {
    this.#checkRangeName(name);
    const item = this.#resolve(address, targets);
    const entries = this.#entries.get(name) ?? [];
    if (entries.some((e) => e.sheet === item.sheet && e.range.intersects(item.range)))
      throw new RangeError('Overlapping name ranges');
    this.#entries.set(name, [...entries, item]);
    this.#register(name, item.sheet).get(item.sheet)!.include(item.range);
  }
  removeEx(input: Input, name: string): void {
    this.#remove(this.#resolve(input), name);
  }
  #remove({ sheet, range }: Entry, name: string): void {
    const entries = this.#entries.get(name);
    if (!entries) {
      this.#checkRangeName(name);
      this.#register(name);
      return;
    }
    const next = entries.flatMap((e) =>
      e.sheet === sheet ? subtract(e.range, range).map((part) => ({ sheet, range: part })) : [e],
    );
    this.#metadata(name)?.remove(sheet, range);
    if (next.length) this.#entries.set(name, next);
    else this.#entries.delete(name);
  }
  removeAllNames(input: Input): void {
    this.#removeAll(this.#resolve(input));
  }
  #removeAll(entry: Entry): void {
    // Reuse the validated location for every name, including getter-backed inputs.
    for (const name of this.#namesFor(entry)) this.#remove(entry, name);
  }
  /** @internal */
  replace(input: Cell, names: readonly string[]): void {
    if (!Array.isArray(names)) throw new TypeError('Expected an array of names');
    const entry = this.#resolve(input);
    const { sheet, range } = entry;
    // A cyclic template must fail before the first membership change.
    const additions = Array.from(new Set(names), (name) => {
      this.#checkRangeName(name);
      return { name, install: this.#metadata(name)?.prepare(sheet, range.top, range.left) };
    });
    this.#removeAll(entry);
    for (const { name, install } of additions) {
      this.#insert(name, entry, false);
      install?.();
    }
  }
  /** @internal */
  spliceNames(
    sheetName: string,
    axis: 'row' | 'column',
    start: number,
    remove: number,
    insert: number,
    only?: string,
  ): void {
    checkSplice(axis, start, remove, insert);
    const sheet = [...this.sheets.values()].find((candidate) => candidate.name === sheetName);
    if (sheet) {
      const move = this.prepareSplice(sheet, axis, start, remove, insert, only);
      move();
    }
  }
  /** @internal Validate all ranges before changing either name scope. */
  prepareSplice(
    sheet: Worksheet,
    axis: 'row' | 'column',
    start: number,
    remove: number,
    insert: number,
    only?: string,
  ): () => void {
    const next = new Map<string, Entry[]>();
    for (const [name, entries] of this.#entries) {
      if (only !== undefined && name !== only) {
        next.set(name, entries);
        continue;
      }
      const moved = entries.flatMap((entry) =>
        entry.sheet === sheet
          ? spliceRange(entry.range, axis, start, remove, insert).map((range) => ({ sheet, range }))
          : [entry],
      );
      if (moved.length) next.set(name, moved);
    }
    return () => {
      for (const [name, matrix] of this.#matrices)
        if (only === undefined || only === name)
          templates.get(matrix)?.splice(sheet, axis, start, remove, insert);
      for (const [name, members] of this.#members)
        if (only === undefined || only === name)
          members.get(sheet)?.splice(axis, start, remove, insert);
      this.#entries = next;
    };
  }
  /** @internal */
  removeSheet(sheet: Worksheet): void {
    for (const members of this.#members.values()) members.delete(sheet);
    for (const matrix of this.#matrices.values()) templates.get(matrix)?.remove(sheet);
    for (const [name, entries] of this.#entries) {
      const next = entries.filter((e) => e.sheet !== sheet);
      if (next.length) this.#entries.set(name, next);
      else this.#entries.delete(name);
    }
  }
  getNamesEx(input: Input): string[] {
    return this.#namesFor(this.#resolve(input));
  }
  #namesFor({ sheet, range }: Entry): string[] {
    const names: string[] = [];
    for (const name of this.#members.keys())
      if (this.#entries.get(name)?.some((e) => e.sheet === sheet && e.range.intersects(range)))
        names.push(name);
    return names;
  }
  readonly #matrices = new Map<string, CellMatrix>();
  #metadata(name: string) {
    const matrix = this.#matrices.get(name);
    return matrix && templates.get(matrix);
  }
  getMatrix(name: string): CellMatrix {
    this.#checkRangeName(name);
    this.#register(name);
    let matrix = this.#matrices.get(name);
    if (!matrix) {
      matrix = new CellMatrix(
        this,
        name,
        (input) => this.#resolve(input),
        () => this.#entries.get(name) ?? [],
        () => this.#members.get(name),
        (sheet) => this.#register(name, sheet),
      );
      this.#matrices.set(name, matrix);
    }
    return matrix;
  }
  getRanges(name: string, matrix?: CellMatrix): DefinedNamesRanges {
    if (matrix) return { name, ranges: matrix.ranges() };
    const entries = this.#entries.get(name);
    if (!entries) return { name, ranges: [] };
    const groups = new Map<Worksheet, Range[]>();
    for (const { sheet, range } of entries) {
      const group = groups.get(sheet) ?? [];
      group.push(range);
      groups.set(sheet, group);
    }
    const ranges: string[] = [];
    for (const sheet of orderedSheets(this.#members.get(name))) {
      const group = groups.get(sheet);
      if (!group) continue;
      const prefix = label(sheet.name) + '!';
      for (const rect of namedRectangles(group)) ranges.push(prefix + rect.$shortRange);
    }
    return { name, ranges };
  }
  forEach(visit: (name: string, cell: NamedAddress) => void): void {
    for (const name of [...this.#members.keys()]) {
      if (this.#entries.has(name)) this.getMatrix(name).forEach((cell) => visit(name, cell));
    }
  }
  get model(): DefinedNamesModel {
    const model: DefinedNamesModel = [];
    for (const name of this.#members.keys())
      if (this.#entries.has(name)) model.push(this.getRanges(name));
    return model;
  }
}

export interface LocalDefinedName extends DefinedNamesRanges, NameAttributes {}

// The worksheet owns the scope. Each range independently tracks its target by identity.
const localScopes = new WeakMap<
  Worksheet,
  {
    registry: NameRegistry;
    attributes: Map<string, NameAttributes>;
  }
>();

export function localDefinedNames(sheet: Worksheet): LocalDefinedName[] | undefined {
  const scope = localScopes.get(sheet);
  if (!scope) return undefined;
  const names = scope.registry.model;
  if (!names.length) return undefined;
  return names.map((record) => ({ ...record, ...scope.attributes.get(record.name) }));
}

export function localNameConstants(sheet: Worksheet): DefinedNameConstant[] | undefined {
  return localScopes.get(sheet)?.registry.constants;
}

export function restoreLocalNames(
  sheet: Worksheet,
  names: LocalDefinedName[] | undefined,
  constants: DefinedNameConstant[] | undefined,
  targets: ReadonlyMap<number, Worksheet>,
  checkpoint?: () => void,
): void {
  if (names !== undefined && !Array.isArray(names))
    throw new TypeError('Expected local defined names');
  if (!names?.length && constants === undefined) {
    localScopes.delete(sheet);
    return;
  }
  // Only the referenced worksheets should survive an import through this registry.
  const registry = new NameRegistry(new Map(), []);
  const attributes = new Map<string, NameAttributes>();
  for (const record of names ?? []) {
    const { name, ranges } = record;
    if (attributes.has(name)) throw new RangeError('Duplicate local defined name');
    if (!Array.isArray(ranges) || !ranges.length) throw new RangeError('Missing local name ranges');
    for (const range of ranges) {
      checkpoint?.();
      if (typeof range !== 'string') throw new TypeError('Expected a qualified range');
      registry.importRange(range, name, targets);
    }
    attributes.set(name, attributesOf(record));
  }
  registry.restoreConstants(constants);
  localScopes.set(sheet, { registry, attributes });
}

// The workbook keeps this public handle across atomic registry replacements.
export class DefinedNames {
  #current: NameRegistry;
  constructor(sheets: ReadonlyMap<number, Worksheet>) {
    this.#current = new NameRegistry(sheets, []);
  }
  get matrixMap(): Readonly<Record<string, CellMatrix>> {
    return this.#current.matrixMap;
  }
  get model(): DefinedNamesModel {
    return this.#current.model;
  }
  set model(model: DefinedNamesModel) {
    const next = new NameRegistry(this.#current.sheets, model);
    next.restoreConstants(this.#current.constants);
    this.#current = next;
  }
  /** @internal */
  get constants(): DefinedNameConstant[] | undefined {
    return this.#current.constants;
  }
  /** @internal */
  restoreConstants(constants: DefinedNameConstant[] | undefined): void {
    this.#current.restoreConstants(constants);
  }
  /** ExcelJS 4.4.0 stores the literal name "undefined" when this argument is omitted. */
  add(address: string, name = 'undefined'): void {
    this.addEx(address, name);
  }
  addEx(input: Input, name: string): void {
    this.#current.addEx(input, name);
  }
  /** @internal */
  importRange(address: string, name: string): void {
    this.#current.importRange(address, name);
  }
  remove(input: Input, name: string): void {
    this.removeEx(input, name);
  }
  removeEx(input: Input, name: string): void {
    this.#current.removeEx(input, name);
  }
  removeAllNames(input: Input): void {
    this.#current.removeAllNames(input);
  }
  /** @internal */
  replace(input: Cell, names: readonly string[]): void {
    this.#current.replace(input, names);
  }
  /** ExcelTS matrices derive addresses from immutable ranges. Legacy matrix
   * adapters may instead carry stale coordinates after an array splice. */
  normaliseMatrix(
    matrix: {
      forEachInSheet(
        sheetName: string,
        visit: (cell: NamedAddress, row: number, col: number) => void,
      ): void;
    },
    sheetName: string,
  ): void {
    if (matrix instanceof CellMatrix) return;
    matrix.forEachInSheet(sheetName, (cell, row, col) => {
      if (!cell || (cell.row === row && cell.col === col)) return;
      checkRow(row);
      const address = columnLabel(col) + row;
      Object.assign(cell, { row, col, address });
    });
  }
  spliceRows(sheetName: string, start: number, remove: number, insert: number): void {
    this.#current.spliceNames(sheetName, 'row', start, remove, insert);
  }
  spliceColumns(sheetName: string, start: number, remove: number, insert: number): void {
    this.#current.spliceNames(sheetName, 'column', start, remove, insert);
  }
  /** @internal */
  splice(
    sheet: Worksheet,
    axis: 'row' | 'column',
    start: number,
    remove: number,
    insert: number,
  ): void {
    const moves = [];
    for (const registry of this.#scopes())
      moves.push(registry.prepareSplice(sheet, axis, start, remove, insert));
    for (const move of moves) move();
  }
  *#scopes() {
    yield this.#current;
    for (const owner of this.#current.sheets.values()) {
      const scope = localScopes.get(owner);
      if (scope) yield scope.registry;
    }
  }
  /** @internal */
  removeSheet(sheet: Worksheet): void {
    for (const registry of this.#scopes()) registry.removeSheet(sheet);
    localScopes.delete(sheet);
  }
  getNames(address: string): string[] {
    return this.getNamesEx(address);
  }
  getNamesEx(input: Input): string[] {
    return this.#current.getNamesEx(input);
  }
  getMatrix(name: string): CellMatrix {
    return this.#current.getMatrix(name);
  }
  getRanges(name: string, matrix?: CellMatrix): DefinedNamesRanges {
    return this.#current.getRanges(name, matrix);
  }
  forEach(visit: (name: string, cell: NamedAddress) => void): void {
    this.#current.forEach(visit);
  }
}
