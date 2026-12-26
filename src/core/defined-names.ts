import { isNameFormula } from './name-formula.js';
import { checkText } from './value.js';
import { checkName } from './defined-name.js';
import { quotedSheetName } from './sheet-name.js';
import { MatrixShape } from './matrix-shape.js';
import { registryView } from './matrix-view.js';
import { templates } from './matrix-template.js';
import { CellMatrix, orderedSheets } from './cell-matrix.js';
import { checkSplice, moveRange, netSplice, spliceRange, wholeAxes } from './splice.js';
import {
  addressCoordinates,
  columnLabel,
  checkRow,
  axisBounds,
  MAX_COLUMNS,
  MAX_ROWS,
  type QualifiedPoint,
} from './address.js';
import { Range, type Location } from './range.js';
import { RangeIndex } from './range-index.js';
import { namedRectangles, subtract } from './regions.js';
import type { Cell } from './cell.js';
import type { ReferenceMoves } from './reference-moves.js';
import type { Worksheet } from './worksheet.js';

export interface DefinedNamesRanges extends NameAttributes {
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

export interface DefinedNameFormula extends NameAttributes {
  name: string;
  formula: string;
}

export interface DefinedNameValues {
  definedNameConstants?: DefinedNameConstant[];
  definedNameFormulas?: DefinedNameFormula[];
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
  // A wrapper typed as ExcelJS Location can hide either qualifier. Resolution
  // still requires a registered sheet before reading or changing any names.
  | (Location & { sheetName?: string; worksheet?: Worksheet })
  | (QualifiedPoint & { worksheet?: Worksheet });
interface Entry {
  sheet: Worksheet;
  range: Range;
}

// Whole rows and columns, such as $15:$15 and $A:$C.
function parseReference(text: string): Range {
  const axis = axisBounds(text);
  if (!axis) return Range.parseCorners(text);
  const { rows, start, end } = axis;
  const range = rows ? new Range(start, 1, end, MAX_COLUMNS) : new Range(1, start, MAX_ROWS, end);
  wholeAxes.add(range);
  return range;
}
function reference(range: Range): string {
  if (!wholeAxes.has(range)) return range.$shortRange;
  const { top, left, bottom, right } = range;
  return left === 1 && right === MAX_COLUMNS
    ? `$${top}:$${bottom}`
    : `$${columnLabel(left)}:$${columnLabel(right)}`;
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

type FiledRanges = Map<Worksheet, RangeIndex<Range>>;
function fileRange(filed: FiledRanges, { sheet, range }: Entry): void {
  const index = filed.get(sheet) ?? new RangeIndex();
  filed.set(sheet, index);
  index.add(range);
}
// A file can hold thousands of records of one name. Keep the index of a list between
// them. Every other edit replaces the list, and its index goes with it.
const filedLists = new WeakMap<readonly Entry[], FiledRanges>();
function filedRanges(entries: readonly Entry[]): FiledRanges {
  let filed = filedLists.get(entries);
  if (!filed) {
    filedLists.set(entries, (filed = new Map()));
    for (const entry of entries) fileRange(filed, entry);
  }
  return filed;
}

// Attributes belong to the active definition. An empty matrix may outlive it.
interface RangeDefinition {
  entries: Entry[];
  attributes: NameAttributes;
}

// Every matrix and registry view belongs to exactly one set of definitions.
// Replacing a workbook model leaves retained views on their original set.
/** @internal */
export class NameRegistry {
  #definitions = new Map<string, RangeDefinition>();
  #constants = new Map<string, DefinedNameConstant>();
  #formulas = new Map<string, DefinedNameFormula>();
  // A name may precede its worksheet. Its ranges wait on a stand-in that holds
  // only the requested sheet name until a worksheet takes that name.
  #missing = new Map<string, Worksheet>();
  #bind(): void {
    for (const [key, missing] of this.#missing) {
      const sheet = [...this.sheets.values()].find((item) => item.name.toLowerCase() === key);
      if (!sheet) continue;
      this.#missing.delete(key);
      for (const [name, members] of this.#members) {
        if (!members.has(missing)) continue;
        const shape = members.get(sheet) ?? new MatrixShape();
        // Keep the position of the sheet in the reference list.
        this.#members.set(
          name,
          new Map(
            Array.from(members, ([item, old]) => (item === missing ? [sheet, shape] : [item, old])),
          ),
        );
        const definition = this.#definitions.get(name);
        if (!definition) continue;
        const { entries, attributes } = definition;
        definition.entries = entries.filter((entry) => entry.sheet !== missing);
        for (const { sheet: owner, range } of entries)
          if (owner === missing) this.#insert(name, { sheet, range }, true, attributes);
      }
    }
  }
  #checkRangeName(name: string) {
    checkName(name);
    if (this.#formulas.has(name)) throw new RangeError('Name already defines a formula');
    if (this.#constants.has(name)) throw new RangeError('Name already defines a constant');
  }
  get values(): DefinedNameValues {
    return {
      ...(this.#constants.size && {
        definedNameConstants: Array.from(this.#constants.values(), (record) => ({ ...record })),
      }),
      ...(this.#formulas.size && {
        definedNameFormulas: Array.from(this.#formulas.values(), (record) => ({ ...record })),
      }),
    };
  }
  restoreValues(
    { definedNameConstants: records, definedNameFormulas }: DefinedNameValues,
    checkpoint?: () => void,
  ) {
    if (records !== undefined && !Array.isArray(records))
      throw new TypeError('Expected defined name constants');
    const constants = new Map<string, DefinedNameConstant>();
    for (const record of records ?? []) {
      checkpoint?.();
      if ('formula' in record || 'ranges' in record)
        throw new TypeError('Ambiguous defined name constant');
      const { name, value } = record;
      checkName(name);
      if (constants.has(name) || this.#members.has(name))
        throw new RangeError('Duplicate defined name');
      if (typeof value === 'string') checkText(value);
      else if (typeof value !== 'boolean' && !Number.isFinite(value))
        throw new TypeError('Invalid defined name constant');
      constants.set(name, { name, value, ...attributesOf(record) });
    }
    if (definedNameFormulas !== undefined && !Array.isArray(definedNameFormulas))
      throw new TypeError('Expected defined name formulas');
    const formulas = new Map<string, DefinedNameFormula>();
    for (const record of definedNameFormulas ?? []) {
      checkpoint?.();
      if ('value' in record || 'ranges' in record)
        throw new TypeError('Ambiguous defined name formula');
      const { name, formula } = record;
      checkName(name);
      if (formulas.has(name) || constants.has(name) || this.#members.has(name))
        throw new RangeError('Duplicate defined name');
      checkText(formula);
      if (!isNameFormula(formula, true)) throw new RangeError('Invalid defined name formula');
      formulas.set(name, { name, formula, ...attributesOf(record) });
    }
    this.#constants = constants;
    this.#formulas = formulas;
  }

  // A matrix and its sheet grids survive removal of the last point, but
  // empty grids do not create defined-name records in the exported model.
  #members = new Map<string, Map<Worksheet, MatrixShape>>();
  #registry: Readonly<Record<string, CellMatrix>> | undefined;
  get matrixMap(): Readonly<Record<string, CellMatrix>> {
    this.#bind();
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
    for (const record of model) {
      const { name, ranges } = record;
      // ExcelJS keeps this hidden name of a filter. The writer derives it from `autoFilter`.
      if (name === '_xlnm._FilterDatabase') continue;
      const attributes = attributesOf(record);
      this.#checkRangeName(name);
      if (!Array.isArray(ranges)) throw new TypeError('Expected a defined ranges array');
      // A repeated key keeps its first position but replaces the previous matrix.
      this.#members.set(name, new Map());
      this.#definitions.delete(name);
      for (const address of ranges) this.addEx(address, name);
      const definition = this.#definitions.get(name);
      if (definition) definition.attributes = attributes;
    }
  }

  #resolve(input: Input, targets = this.sheets, create = false): Entry {
    this.#bind();
    let sheetName: string | undefined, range: Range;
    if (typeof input === 'string') {
      const separator = input.lastIndexOf('!');
      if (separator <= 0) throw new RangeError('A sheet-qualified reference is required');
      sheetName = input.slice(0, separator);
      if (sheetName.startsWith("'") && sheetName.endsWith("'"))
        sheetName = sheetName.slice(1, -1).replaceAll("''", "'");
      range = parseReference(input.slice(separator + 1));
    } else {
      if ('top' in input) {
        range = new Range(input.top, input.left, input.bottom, input.right);
      } else {
        const { row, col } = addressCoordinates(input);
        range = new Range(row, col, row, col);
      }
      const { worksheet } = input;
      if (worksheet) {
        if (
          this.sheets.get(worksheet.id) !== worksheet &&
          this.#missing.get(worksheet.name?.toLowerCase()) !== worksheet
        )
          throw new RangeError('Detached worksheet');
        return { sheet: worksheet, range };
      }
      sheetName = input.sheetName;
    }
    return { sheet: this.resolveSheet(sheetName, targets, create), range };
  }

  resolveSheet(sheetName: string | undefined, targets = this.sheets, create = false): Worksheet {
    if (typeof sheetName !== 'string')
      throw new RangeError('A sheet-qualified reference is required');
    const key = sheetName.toLowerCase();
    for (const sheet of targets.values()) if (sheet.name.toLowerCase() === key) return sheet;
    let missing = this.#missing.get(key);
    if (!missing && create) this.#missing.set(key, (missing = { name: sheetName } as Worksheet));
    if (missing) return missing;
    throw new RangeError('Unknown worksheet in defined name');
  }

  addEx(input: Input, name: string, source: 'names' | 'matrix' = 'names'): void {
    this.#checkRangeName(name);
    const entry = this.#resolve(
      input,
      this.sheets,
      source === 'names' && typeof input === 'string',
    );
    // DefinedNames applies the template to every new address. Matrix
    // rectangle methods bypass it, even for an explicit A1:A1 rectangle.
    const rectangle =
      typeof input === 'string'
        ? input.slice(input.lastIndexOf('!') + 1).includes(':')
        : 'top' in input;
    this.#insert(name, entry, source === 'names' || !rectangle);
  }
  #insert(
    name: string,
    { sheet, range }: Entry,
    applyTemplate: boolean,
    attributes: NameAttributes = this.#definitions.get(name)?.attributes ?? {},
  ) {
    const current = this.#definitions.get(name)?.entries ?? [];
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
    this.#definitions.set(name, { entries, attributes });
    this.#register(name, sheet).get(sheet)!.include(range);
  }
  /** @internal Import only non-overlapping references into a staged registry. */
  importRanges(record: DefinedNamesRanges, targets = this.sheets, checkpoint?: () => void): void {
    const { name, ranges } = record;
    this.#checkRangeName(name);
    if (!Array.isArray(ranges) || !ranges.length) throw new RangeError('Missing name ranges');
    const attributes = attributesOf(record);
    const previous = this.#definitions.get(name);
    if (
      previous &&
      (previous.attributes.hidden !== attributes.hidden ||
        previous.attributes.comment !== attributes.comment)
    )
      throw new RangeError('Conflicting defined name attributes');
    const known = previous && filedRanges(previous.entries);
    const added = new Map<Worksheet, RangeIndex<Range>>();
    const items: Entry[] = [];
    for (const address of ranges) {
      checkpoint?.();
      if (typeof address !== 'string') throw new TypeError('Expected a qualified range');
      const item = this.#resolve(address, targets);
      const { sheet, range } = item;
      const index = added.get(sheet) ?? new RangeIndex();
      if (index.find(range).length || known?.get(sheet)?.find(range).length)
        throw new RangeError('Overlapping name ranges');
      added.set(sheet, index);
      index.add(range);
      items.push(item);
    }
    // No walk can hold the list of a staged registry, so records of one name share it.
    const entries = previous?.entries ?? [];
    for (const item of items) {
      entries.push(item);
      if (known) fileRange(known, item);
      this.#register(name, item.sheet).get(item.sheet)!.include(item.range);
    }
    if (!previous) this.#definitions.set(name, { entries, attributes });
  }
  removeEx(input: Input, name: string): void {
    this.#remove(this.#resolve(input), name);
  }
  #remove({ sheet, range }: Entry, name: string): void {
    const definition = this.#definitions.get(name);
    if (!definition) {
      this.#checkRangeName(name);
      this.#register(name);
      return;
    }
    const next = definition.entries.flatMap((e) =>
      e.sheet === sheet ? subtract(e.range, range).map((part) => ({ sheet, range: part })) : [e],
    );
    this.#metadata(name)?.remove(sheet, range);
    if (next.length) definition.entries = next;
    else this.#definitions.delete(name);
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
      return {
        name,
        attributes: this.#definitions.get(name)?.attributes,
        install: this.#metadata(name)?.prepare(sheet, range.top, range.left),
      };
    });
    this.#removeAll(entry);
    for (const { name, attributes, install } of additions) {
      this.#insert(name, entry, false, attributes);
      install?.();
    }
  }
  /** @internal Move only the selected row. Stage template copies before editing membership. */
  spliceMatrixRow(
    name: string,
    sheet: Worksheet,
    row: number,
    start: number,
    remove: number,
    insert: number,
    columns: readonly number[],
  ): void {
    if (this.resolveSheet(sheet.name) !== sheet) throw new RangeError('Detached matrix sheet');
    this.#checkRangeName(name);
    checkSplice('column', start, remove, insert);
    const template = this.#metadata(name);
    const additions = columns.map((col) => ({
      range: new Range(row, col, row, col),
      install: template?.prepare(sheet, row, col),
    }));
    const current = this.#definitions.get(name);
    const entries = current?.entries.flatMap((entry) =>
      entry.sheet !== sheet
        ? [entry]
        : spliceRange(entry.range, 'column', start, remove, insert, row).map((range) => ({
            sheet,
            range,
          })),
    );
    template?.splice(sheet, 'column', start, remove, insert, row);
    if (current && entries?.length) current.entries = entries;
    else this.#definitions.delete(name);
    for (const { range, install } of additions) {
      this.#insert(name, { sheet, range }, false, current?.attributes);
      install?.();
    }
  }
  /** @internal Keep name attributes even if an earlier row temporarily empties the name. */
  replaceMatrixRows(
    name: string,
    sheet: Worksheet,
    changes: readonly { row: number; runs: { left: number; right: number }[] }[],
    shift?: { start: number; remove: number; insert: number },
  ): void {
    const attributes = this.#definitions.get(name)?.attributes;
    if (shift) {
      if (this.resolveSheet(sheet.name) !== sheet) throw new RangeError('Detached matrix sheet');
      const { start, remove, insert } = shift;
      checkSplice('row', start, remove, insert);
      const move = this.prepareSplice(sheet, 'row', start, remove, insert, name);
      move();
    }
    for (const { row, runs } of changes) {
      this.removeEx(
        {
          worksheet: sheet,
          sheetName: sheet.name,
          top: row,
          bottom: row,
          left: 1,
          right: MAX_COLUMNS,
        },
        name,
      );
      for (const { left, right } of runs)
        this.#insert(name, { sheet, range: new Range(row, left, row, right) }, false, attributes);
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
    grow = false,
  ): () => void {
    this.#bind();
    // An insertion splits a range in ExcelJS. In Excel the range grows, and a replaced
    // line stays in it.
    const lines = grow ? netSplice({ axis, start, remove, insert }) : undefined;
    if (lines) ({ start, remove, insert } = lines);
    const edit = (range: Range) => {
      if (!lines) return spliceRange(range, axis, start, remove, insert);
      const moved = moveRange(range, lines);
      return moved ? [moved] : [];
    };
    const next = new Map<string, RangeDefinition>();
    for (const [name, definition] of this.#definitions) {
      if (only !== undefined && name !== only) {
        next.set(name, definition);
        continue;
      }
      const moved = definition.entries.flatMap((entry) =>
        entry.sheet === sheet ? edit(entry.range).map((range) => ({ sheet, range })) : [entry],
      );
      if (moved.length) next.set(name, { entries: moved, attributes: definition.attributes });
    }
    return () => {
      for (const [name, matrix] of this.#matrices)
        if (only === undefined || only === name)
          templates.get(matrix)?.splice(sheet, axis, start, remove, insert, undefined, edit);
      for (const [name, members] of this.#members)
        if (only === undefined || only === name) {
          const shape = members.get(sheet);
          shape?.splice(axis, start, remove, insert);
          if (lines)
            for (const entry of next.get(name)?.entries ?? [])
              if (entry.sheet === sheet) shape?.include(entry.range);
        }
      this.#definitions = next;
    };
  }
  /** @internal Stage moved references. A reference without a sheet name stays, because
   * it means the sheet that uses the name. */
  prepareFormulas(move: ReferenceMoves): () => void {
    const updates: [DefinedNameFormula, string][] = [];
    for (const record of this.#formulas.values()) {
      const formula = move.formula(record.formula, false);
      if (formula !== record.formula) updates.push([record, formula]);
    }
    return () => {
      for (const [record, formula] of updates) record.formula = formula;
    };
  }
  /** @internal */
  removeSheet(sheet: Worksheet): void {
    this.#bind();
    for (const members of this.#members.values()) members.delete(sheet);
    for (const matrix of this.#matrices.values()) templates.get(matrix)?.remove(sheet);
    for (const [name, definition] of this.#definitions) {
      const next = definition.entries.filter((e) => e.sheet !== sheet);
      if (next.length) definition.entries = next;
      else this.#definitions.delete(name);
    }
  }
  getNamesEx(input: Input): string[] {
    return this.#namesFor(this.#resolve(input));
  }
  #namesFor({ sheet, range }: Entry): string[] {
    const names: string[] = [];
    for (const name of this.#members.keys())
      if (
        this.#definitions
          .get(name)
          ?.entries.some((e) => e.sheet === sheet && e.range.intersects(range))
      )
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
        () => this.#definitions.get(name)?.entries ?? [],
        () => this.#members.get(name),
        (sheet) => this.#register(name, sheet),
      );
      this.#matrices.set(name, matrix);
    }
    return matrix;
  }
  getRanges(name: string, matrix?: CellMatrix): DefinedNamesRanges {
    this.#bind();
    if (matrix) return { ...matrix.rangeRecord(), name };
    const definition = this.#definitions.get(name);
    if (!definition) return { name, ranges: [] };
    const { entries, attributes } = definition;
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
      const prefix = quotedSheetName(sheet.name, /^\w+$/) + '!';
      for (const rect of namedRectangles(group)) ranges.push(prefix + reference(rect));
    }
    return { name, ranges, ...attributes };
  }
  forEach(visit: (name: string, cell: NamedAddress) => void): void {
    this.#bind();
    for (const name of [...this.#members.keys()]) {
      if (this.#definitions.has(name)) this.getMatrix(name).forEach((cell) => visit(name, cell));
    }
  }
  /** @internal */
  bind(): void {
    this.#bind();
  }
  /** @internal A file that names an absent worksheet would need repair. */
  get writableModel(): DefinedNamesModel {
    const model = this.model;
    for (const [name, { entries }] of this.#definitions)
      for (const { sheet } of entries)
        if (this.#missing.get(sheet.name.toLowerCase()) === sheet)
          throw new RangeError(
            `Defined name "${name}" refers to a missing worksheet "${sheet.name}"`,
          );
    return model;
  }
  get model(): DefinedNamesModel {
    this.#bind();
    const model: DefinedNamesModel = [];
    for (const name of this.#members.keys())
      if (this.#definitions.has(name)) model.push(this.getRanges(name));
    return model;
  }
}

export interface LocalDefinedName extends DefinedNamesRanges {}

// The worksheet owns the scope. Each range independently tracks its target by identity.
const localScopes = new WeakMap<Worksheet, NameRegistry>();

export function localDefinedNames(sheet: Worksheet): LocalDefinedName[] | undefined {
  const names = localScopes.get(sheet)?.model;
  return names?.length ? names : undefined;
}

export function localNameValues(sheet: Worksheet): DefinedNameValues {
  return localScopes.get(sheet)?.values ?? {};
}

export function restoreLocalNames(
  sheet: Worksheet,
  names: LocalDefinedName[] | undefined,
  values: DefinedNameValues,
  targets: ReadonlyMap<number, Worksheet>,
  checkpoint?: () => void,
): void {
  if (names !== undefined && !Array.isArray(names))
    throw new TypeError('Expected local defined names');
  if (
    !names?.length &&
    values.definedNameConstants === undefined &&
    values.definedNameFormulas === undefined
  ) {
    localScopes.delete(sheet);
    return;
  }
  // Only the referenced worksheets should survive an import through this registry.
  const registry = new NameRegistry(new Map(), []);
  const seen = new Set<string>();
  for (const record of names ?? []) {
    if (seen.has(record.name)) throw new RangeError('Duplicate local defined name');
    seen.add(record.name);
    registry.importRanges(record, targets, checkpoint);
  }
  registry.restoreValues(values, checkpoint);
  localScopes.set(sheet, registry);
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
    next.restoreValues(this.#current.values);
    this.#current = next;
  }
  /** @internal */
  bind(): void {
    this.#current.bind();
  }
  /** @internal */
  get writableModel(): DefinedNamesModel {
    return this.#current.writableModel;
  }
  /** @internal */
  get values(): DefinedNameValues {
    return this.#current.values;
  }
  /** @internal */
  restoreValues(values: DefinedNameValues, checkpoint?: () => void): void {
    this.#current.restoreValues(values, checkpoint);
  }
  /** ExcelJS 4.4.0 stores the literal name "undefined" when this argument is omitted. */
  add(address: string, name = 'undefined'): void {
    this.addEx(address, name);
  }
  addEx(input: Input, name: string): void {
    this.#current.addEx(input, name);
  }
  /** @internal */
  importRanges(record: DefinedNamesRanges, checkpoint?: () => void): void {
    this.#current.importRanges(record, this.#current.sheets, checkpoint);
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
    grow = false,
  ): void {
    const moves = [];
    for (const registry of this.#scopes())
      moves.push(registry.prepareSplice(sheet, axis, start, remove, insert, undefined, grow));
    for (const move of moves) move();
  }
  /** @internal */
  prepareFormulas(move: ReferenceMoves): (() => void)[] {
    return Array.from(this.#scopes(), (registry) => registry.prepareFormulas(move));
  }
  *#scopes() {
    yield this.#current;
    for (const owner of this.#current.sheets.values()) {
      const scope = localScopes.get(owner);
      if (scope) yield scope;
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
