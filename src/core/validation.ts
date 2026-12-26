import { looseFlag } from './loose.js';
import { isDate } from './date.js';
import { Range } from './range.js';
import { RangeIndex } from './range-index.js';
import type { ReferenceMoves } from './reference-moves.js';
import { subtract } from './regions.js';
import { ruleCell, RuleMoves, type RuleCell } from './rule-moves.js';
import { moveRange } from './splice.js';
import { translateFormula } from './translate.js';
import { checkText, formulaText } from './value.js';

const kinds = ['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'] as const;
export const errorStyles: readonly string[] = ['stop', 'warning', 'information', 'error'];
const operators = [
  'between',
  'notBetween',
  'equal',
  'notEqual',
  'greaterThan',
  'lessThan',
  'greaterThanOrEqual',
  'lessThanOrEqual',
] as const;
export type DataValidationOperator = (typeof operators)[number];
type BoundFormula = string | number | Date;
type ValidationFormula = BoundFormula | boolean;
type SingleKind = 'list' | 'custom';
type BoundKind = Exclude<(typeof kinds)[number], SingleKind>;
interface ValidationOptions {
  allowBlank?: boolean;
  showErrorMessage?: boolean;
  showInputMessage?: boolean;
  error?: string;
  errorTitle?: string;
  errorStyle?: string;
  prompt?: string;
  promptTitle?: string;
}
interface FormulaValidation<Kind, Values> extends ValidationOptions {
  type: Kind;
  formulae: Values;
  operator?: DataValidationOperator;
}
interface UnrestrictedValidation extends ValidationOptions {
  type: 'any';
  formulae?: [];
  operator?: never;
}
export type DataValidation =
  | FormulaValidation<SingleKind, ValidationFormula[]>
  | FormulaValidation<BoundKind, BoundFormula[]>
  | UnrestrictedValidation;
export type DataValidationInput =
  | FormulaValidation<SingleKind, readonly ValidationFormula[]>
  // Any rule kind accepts ordinary bounds. Keep booleans specific to
  // single-formula rules even when a caller forwards a union of kinds.
  | FormulaValidation<BoundKind | SingleKind, readonly BoundFormula[]>
  | (ValidationOptions & { type?: 'any'; formulae?: readonly []; operator?: never });

export const validationFlags = ['allowBlank', 'showErrorMessage', 'showInputMessage'] as const;
export const validationText = [
  'error',
  'errorTitle',
  'errorStyle',
  'prompt',
  'promptTitle',
] as const;

// Scoped to one detached model transfer or one worksheet import.
// Array checks that depend on the rule must still run for every owner.
export class ValidationCopies {
  readonly rules = new WeakMap<DataValidationInput, DataValidation>();
  readonly arrays = new WeakMap<readonly ValidationFormula[], ValidationFormula[]>();
  readonly dates = new WeakMap<Date, Date>();
}

function copyFormula(value: ValidationFormula, copies?: ValidationCopies): ValidationFormula {
  if (typeof value === 'string') {
    checkText(value);
    if (!formulaText(value)) throw new RangeError('Empty validation formula');
    return value;
  }
  if (typeof value === 'boolean') return value;
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  if (isDate(value)) {
    const existing = copies?.dates.get(value);
    if (existing) return existing;
    const date = new Date(value);
    if (Number.isFinite(date.getTime())) {
      copies?.dates.set(value, date);
      return date;
    }
  }
  throw new TypeError('Invalid validation formula');
}

// ExcelJS accepts any number of formulae, including none. OOXML holds two.
function copyFormulae(
  input: readonly ValidationFormula[] | undefined,
  copies?: ValidationCopies,
): ValidationFormula[] | undefined {
  if (input === undefined) return undefined;
  if (!Array.isArray(input)) throw new TypeError('Expected validation formulae');
  input = plainArray(input);
  let result = copies?.arrays.get(input);
  if ((result ?? input).length > 2) throw new RangeError('Invalid validation formula count');
  if (!result) {
    result = [];
    for (let i = 0; i < input.length; i++) result.push(copyFormula(input[i]!, copies));
    copies?.arrays.set(input, result);
  }
  return result;
}

// Excel repairs or refuses a file with longer texts. Loaded rules keep theirs.
const textLimits = { errorTitle: 32, promptTitle: 32, error: 255, prompt: 255 } as const;

function checkLimits(rule: DataValidation): void {
  for (const [key, limit] of Object.entries(textLimits) as [keyof typeof textLimits, number][])
    if ((rule[key]?.length ?? 0) > limit)
      throw new RangeError(`Validation ${key} exceeds ${limit} characters`);
  const list = rule.type === 'list' ? rule.formulae?.[0] : undefined;
  if (typeof list !== 'string') return;
  // Only a list typed into the rule counts, not a reference to cells.
  const items = /^"(.*)"$/s.exec(formulaText(list))?.[1];
  if (items !== undefined && items.replaceAll('""', '"').length > 255)
    throw new RangeError(
      'A typed validation list exceeds 255 characters. Refer to a range of cells instead',
    );
}

function prepareRule(
  rule: DataValidationInput,
  mode: 'live' | 'snapshot',
  copies?: ValidationCopies,
): DataValidation {
  if (!rule || typeof rule !== 'object' || Array.isArray(rule))
    throw new TypeError('Expected a validation rule');
  const existing = copies?.rules.get(rule);
  if (existing) return existing;
  // Null means unset.
  const type = rule.type ?? 'any';
  const operator = rule.operator ?? undefined;
  const formulae = rule.formulae ?? undefined;
  if (
    (type !== 'any' && !kinds.includes(type)) ||
    (operator !== undefined && !operators.includes(operator))
  )
    throw new RangeError('Invalid validation type or operator');
  const values = copyFormulae(formulae, copies);
  if (type !== 'date' && values?.some(isDate)) throw new TypeError('Invalid validation formula');
  // A list or custom rule may have captured the same array already.
  if (type !== 'list' && type !== 'custom' && values?.some((value) => typeof value === 'boolean'))
    throw new TypeError('Invalid validation formula');
  const result = { type } as DataValidation;
  if (values) result.formulae = values as BoundFormula[];
  if (operator !== undefined) result.operator = operator as DataValidationOperator;
  for (const key of validationFlags) {
    const value = looseFlag(rule[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid validation flag');
    result[key] = value;
  }
  for (const key of validationText) {
    const input = (rule[key] ?? undefined) as unknown;
    // ExcelJS writes no alert style for these.
    if (key === 'errorStyle' && (input === '' || input === 0)) continue;
    const value = (Number.isFinite(input) ? String(input) : input) as string | undefined;
    if (value === undefined) continue;
    // ExcelJS writes any other word, which makes an invalid file.
    if (key === 'errorStyle' && !errorStyles.includes(value))
      throw new RangeError('Invalid validation error style');
    checkText(value);
    result[key] = value;
  }
  if (mode === 'live') checkLimits(result);
  copies?.rules.set(rule, result);
  // Retain ordinary caller records after validation. Frozen inputs need an editable copy.
  if (
    mode === 'live' &&
    rule.type !== undefined &&
    !Object.isFrozen(rule) &&
    (formulae === undefined || !Object.isFrozen(formulae))
  )
    return rule as DataValidation;
  return result;
}

// The relative references of a rule count from one cell. An area names it only
// if that is not its own first cell, after a split or beside another area.
interface RuleSource extends RuleCell {
  /** The areas of the record in the file. */
  readonly areas: ReadonlySet<string>;
}
function ruleSource(areas: readonly Range[]): RuleSource {
  return { ...ruleCell(areas), areas: new Set(areas.map((range) => range.shortRange)) };
}

interface Region {
  range: Range;
  rule: DataValidation | undefined;
  source?: RuleSource | undefined;
  /** The cell that a copied rule was read from. */
  copied?: Origin | undefined;
  /** What a read returns for this area, once a caller has asked for it. */
  link?: DataValidation | undefined;
}
/** Holds while the rule has this array. The references in a new array of the
 * caller count from the area itself, as ExcelJS writes them. */
interface Origin extends RuleCell {
  readonly formulae: readonly ValidationFormula[];
}
/** The rule with references that count from another cell. */
export function moveRule(rule: DataValidation, from: RuleCell, to: RuleCell): DataValidation {
  if (from.row === to.row && from.col === to.col) return rule;
  const { formulae } = rule;
  const moved = formulae?.map((value) =>
    typeof value === 'string'
      ? translateFormula(value, to.row - from.row, to.col - from.col)
      : value,
  );
  return moved?.some((value, i) => value !== formulae?.[i])
    ? ({ ...rule, formulae: moved } as DataValidation)
    : rule;
}
/** The cell that the references of the rule in this area count from. */
function originOf({ range, rule, source, copied }: Region): RuleCell {
  if (copied && rule?.formulae === copied.formulae) return copied;
  return source ?? { row: range.top, col: range.left };
}
/** The rule with references that count from the first cell of this area. */
function ownRule(region: Region): DataValidation | undefined {
  const { range, rule } = region;
  return rule && moveRule(rule, originOf(region), { row: range.top, col: range.left });
}

// A rule read from the sheet is often assigned to other cells, directly or as a
// spread copy. It then moves with the cell, as a copy in Excel does. The formula
// array tells which cell its text counts from. A caller's own rule can serve several
// areas, so its array is never marked. A read returns a link to the rule instead,
// with another array. A mark is final once a caller can see the array. Null means
// that several areas of one model share it.
const origins = new WeakMap<readonly ValidationFormula[], RuleCell | null>();
const links = new WeakMap<object, { rule: DataValidation; origin: Origin }>();
const linkedArrays = new WeakMap<readonly ValidationFormula[], readonly ValidationFormula[]>();
const plainArray = (formulae: readonly ValidationFormula[]) =>
  linkedArrays.get(formulae) ?? formulae;

const sameCell = (a: RuleCell | null | undefined, b: RuleCell) =>
  a?.row === b.row && a.col === b.col;

/** Mark a rule that no caller holds yet. A constant rule counts from no cell. */
function mark(rule: DataValidation, { row, col }: RuleCell): DataValidation {
  const { formulae } = rule;
  if (formulae && hasRelativeReference(rule)) {
    const known = origins.get(formulae);
    if (known === undefined) origins.set(formulae, { row, col });
    else if (!sameCell(known, { row, col })) origins.set(formulae, null);
  }
  return rule;
}
// In a range each cell reads a relative reference from its own position, so
// cells with the same formula text would no longer check the same cells.
export function hasRelativeReference({ formulae }: DataValidation): boolean {
  return !!formulae?.some((value) => {
    if (typeof value !== 'string') return false;
    const text = formulaText(value);
    return translateFormula(text, 1, 1) !== translateFormula(text, 0, 0);
  });
}
/** Every access and edit reaches the rule. Only its present array is another object. */
function linkRule(
  rule: DataValidation,
  formulae: ValidationFormula[],
  { row, col }: RuleCell,
): DataValidation {
  const linked = new Proxy(formulae, {});
  origins.set(linked, { row, col });
  linkedArrays.set(linked, plainArray(formulae));
  const link: DataValidation = new Proxy(rule, {
    get(target, key) {
      const value: unknown = Reflect.get(target, key);
      if (key !== 'formulae' || value !== formulae) return value;
      // A proxy must report the value of a field that a caller froze later.
      return Object.getOwnPropertyDescriptor(target, key)?.writable === false ? value : linked;
    },
    set(target, key, value, receiver) {
      // Callers assign what they read. Another area can link the same array.
      if (key === 'formulae' && plainArray(value) === plainArray(formulae)) value = formulae;
      return Reflect.set(target, key, value, receiver === link ? target : receiver);
    },
  });
  links.set(link, { rule, origin: { row, col, formulae } });
  return link;
}
/** The rule of an area as a caller sees it. */
function handOut(region: Region): DataValidation | undefined {
  const { rule, link } = region;
  const formulae: ValidationFormula[] | undefined = rule?.formulae;
  if (!rule || !formulae) return rule;
  const origin = originOf(region);
  if (sameCell(origins.get(formulae), origin)) return rule;
  const former = link && links.get(link)!.origin;
  if (former?.formulae === formulae && sameCell(former, origin)) return link;
  // Without a relative reference the origin makes no difference.
  return hasRelativeReference(rule) ? (region.link = linkRule(rule, formulae, origin)) : rule;
}
/** The rule behind a caller's record, and the cell it counts from if the caller read it. */
function received(input: DataValidationInput): {
  rule: DataValidationInput;
  origin?: RuleCell | undefined;
} {
  const link = links.get(input);
  if (link) {
    const { rule, origin } = link;
    return rule.formulae === origin.formulae ? { rule, origin } : { rule };
  }
  const marked = Array.isArray(input?.formulae) ? origins.get(input.formulae) : undefined;
  return { rule: input, origin: marked ?? undefined };
}
/** @internal A model setter clones its input, which neither a live view nor the
 * origin of a rule survives. References then count from the first cell of a key. */
export function plainRules<T extends DataValidation | undefined>(input: Record<string, T>) {
  const result: Record<string, T | DataValidation> = {};
  for (const key of Object.keys(input)) {
    const value = input[key]!;
    if (!value) {
      result[key] = value;
      continue;
    }
    const { rule, origin } = received(value);
    const { top: row, left: col } = Range.parseCorners(key);
    const moved = origin
      ? moveRule(rule as DataValidation, origin, { row, col })
      : (rule as DataValidation);
    const formulae = moved.formulae && linkedArrays.get(moved.formulae);
    result[key] = formulae ? ({ ...moved, formulae } as DataValidation) : moved;
  }
  return result;
}
/** The formulas of a rule, and the rule with other ones that count from a cell. */
function ruleTexts(
  rule: DataValidation | undefined,
): [string[], (next: readonly string[], cell: RuleCell) => DataValidation | undefined] {
  const formulae: readonly ValidationFormula[] = rule?.formulae ? plainArray(rule.formulae) : [];
  const texts = formulae.filter((value) => typeof value === 'string');
  return [
    texts,
    (next, cell) => {
      // A caller can hold this rule, or use it for other cells as well.
      if (!rule || next.every((text, i) => text === texts[i])) return rule;
      const values = next.values();
      const moved = formulae.map((value) =>
        typeof value === 'string' ? values.next().value! : value,
      );
      return mark({ ...rule, formulae: moved } as DataValidation, cell);
    },
  ];
}
// Regions are disjoint. One without its own entry for a cell can hold that cell
// only in a larger area, so setting one rule per cell skips the other cells.
class Regions extends Map<string, Region> {
  #areas = new RangeIndex<Range>();
  #cells = new RangeIndex<Range>();
  override set(key: string, region: Region): this {
    const { range } = region;
    const former = this.get(key);
    const index = range.count > 1 ? this.#areas : this.#cells;
    if (former) index.delete(former.range);
    index.add(range);
    return super.set(key, region);
  }
  override delete(key: string): boolean {
    const range = this.get(key)?.range;
    if (range) (range.count > 1 ? this.#areas : this.#cells).delete(range);
    return super.delete(key);
  }
  /** Keep the views of this index. */
  load(regions: Iterable<Region>): void {
    this.clear();
    this.#areas = new RangeIndex();
    this.#cells = new RangeIndex();
    for (const region of regions) this.set(region.range.shortRange, region);
  }
  /** The regions that share a cell with this range. A single cell with its own
   * entry is left out. */
  near(range: Range): Region[] {
    const areas = this.#areas.find(range);
    const found = range.count > 1 ? areas.concat(this.#cells.find(range)) : areas;
    return found.map((item) => this.get(item.shortRange)!);
  }
}
type ValidationMap = Record<string, DataValidation | undefined>;

function put(
  regions: Regions,
  range: Range,
  rule: DataValidation | undefined,
  source?: RuleSource,
  copied?: Origin,
): void {
  regions.set(range.shortRange, { range, rule, source, copied });
}

// Maintain disjoint rectangles. Clearing a cell inside a larger region creates
// an exception without allocating the other cells or adding a redundant rule.
function replace(
  regions: Regions,
  range: Range,
  rule: DataValidation | undefined,
  source?: RuleSource,
  copied?: Origin,
): void {
  if (!regions.has(range.shortRange)) {
    let split = false;
    for (const current of regions.near(range)) {
      regions.delete(current.range.shortRange);
      const { top: row, left: col } = current.range;
      const former = current.source ?? { row, col, areas: new Set() };
      for (const part of subtract(current.range, range))
        put(regions, part, current.rule, former, current.copied);
      split = true;
    }
    if (split && !rule) return;
  }
  put(regions, range, rule, source, copied);
}

function insertDisjoint(
  regions: Regions,
  range: Range,
  rule: DataValidation | undefined,
  copied?: Origin,
) {
  if (regions.has(range.shortRange) || regions.near(range).length)
    throw new RangeError('Overlapping validation rules');
  put(regions, range, rule, undefined, copied);
}

function mapRange(key: PropertyKey): Range {
  if (typeof key !== 'string') throw new TypeError('Expected a validation address');
  const range = Range.parse(key);
  if (key !== range.shortRange) throw new RangeError('Expected a canonical validation address');
  return range;
}

/** The rule that is kept for a caller's record, and its cell if the caller read it. */
function assigned(
  input: DataValidationInput | undefined,
  { top: row, left: col }: Range,
): [rule?: DataValidation, copied?: Origin] {
  if (input === undefined) return [];
  const { rule: own, origin } = received(input);
  const rule = prepareRule(own, 'live');
  // A frozen rule was copied.
  if (rule !== own) mark(rule, origin ?? { row, col });
  const { formulae } = rule;
  // Text that the caller adds to a constant rule later counts from the new cell.
  return origin && formulae && hasRelativeReference(rule)
    ? [rule, { row: origin.row, col: origin.col, formulae }]
    : [rule];
}

function assign(regions: Regions, range: Range, input: DataValidationInput | undefined): void {
  const [rule, copied] = assigned(input, range);
  replace(regions, range, rule, undefined, copied);
}

// Keep one index for lookup and enumeration. A held view captures its original
// index, so replacing the entire model detaches the old view without copying it.
function addressMap(regions: Regions): ValidationMap {
  return new Proxy<ValidationMap>(
    {},
    {
      get(target, key, receiver) {
        if (typeof key === 'string' && regions.has(key)) return handOut(regions.get(key)!);
        return Reflect.get(target, key, receiver);
      },
      has(target, key) {
        return (typeof key === 'string' && regions.has(key)) || Reflect.has(target, key);
      },
      ownKeys: () => Array.from(regions.keys()),
      getOwnPropertyDescriptor(_target, key) {
        const region = typeof key === 'string' ? regions.get(key) : undefined;
        if (!region) return undefined;
        return {
          value: handOut(region),
          configurable: true,
          enumerable: true,
          writable: true,
        };
      },
      set(_target, key, value: DataValidationInput | undefined) {
        const range = mapRange(key);
        assign(regions, range, value);
        return true;
      },
      deleteProperty(_target, key) {
        if (typeof key === 'string') regions.delete(key);
        return true;
      },
      defineProperty: () => false,
      setPrototypeOf: () => false,
      preventExtensions: () => false,
    },
  );
}

export interface ValidationRecord {
  readonly ref: string;
  /** The first cell. */
  readonly cell: RuleCell;
  readonly rule: DataValidation | undefined;
  /** The cell that the references of the rule count from. */
  readonly origin: RuleCell;
}

export class DataValidations {
  #regions = new Regions();
  #model: ValidationMap | undefined;
  add(address: string, validation: DataValidationInput): DataValidation {
    const range = Range.parse(address);
    assign(this.#regions, range, validation);
    // Clearing part of a larger area leaves no region.
    const region = this.#regions.get(range.shortRange);
    return (region?.rule === validation ? validation : region && handOut(region)) as DataValidation;
  }
  /** @internal A later XLSX record wins over the cells it shares with an
   * earlier one, as in ExcelJS. Reports the extra pieces that each area left,
   * so the reader can bound the growth. */
  loadRanges(
    ranges: readonly Range[],
    validation: DataValidation,
    copies: ValidationCopies,
    grow: (pieces: number) => void,
  ): void {
    const [{ top: row, left: col }] = ranges as [Range];
    const source = ranges.length > 1 ? ruleSource(ranges) : undefined;
    const rule = mark(prepareRule(validation, 'snapshot', copies), source ?? { row, col });
    for (const range of ranges) {
      const before = this.#regions.size;
      replace(this.#regions, range, rule, source);
      grow(Math.max(0, this.#regions.size - before - 1));
    }
  }
  /** @internal Rectangles of one model must be disjoint. */
  importRange(
    address: string,
    validation: DataValidation | undefined,
    copies?: ValidationCopies,
  ): void {
    const range = Range.parseCorners(address);
    const rule =
      validation === undefined
        ? undefined
        : mark(prepareRule(validation, 'snapshot', copies), { row: range.top, col: range.left });
    insertDisjoint(this.#regions, range, rule);
  }
  remove(address: string): void {
    replace(this.#regions, Range.parse(address), undefined);
  }
  find(address: string): DataValidation | undefined {
    const exact = this.#regions.get(address);
    if (exact) return handOut(exact);
    const target = Range.parse(address);
    for (const region of this.#regions.near(target)) {
      const { range } = region;
      if (range.contains(target.top, target.left) && range.contains(target.bottom, target.right))
        return handOut(region);
    }
    return undefined;
  }
  /** @internal The value of a merge moves from a deleted master to a remaining
   * cell. Move a rule inside the merge along. A larger rule stays in place. */
  follow(from: string, merge: Range, to: string, next: Range): void {
    if (from === to || !this.#regions.size) return;
    // Regions are disjoint. An exact key needs no scan.
    const region =
      this.#regions.get(from) ??
      this.#regions.get(merge.shortRange) ??
      this.#regions.near(Range.parse(from))[0];
    if (!region?.rule) return;
    const { range } = region;
    const rule = ownRule(region);
    if (merge.contains(range.tl) && merge.contains(range.br))
      this.#regions.delete(range.shortRange);
    else if (range.contains(to)) return;
    replace(this.#regions, range.range === merge.range ? next : Range.parse(to), rule);
  }
  /** @internal Stage an edit of rows or columns. The result applies it and returns the
   * rules of the sheet. They are another object if other sheets use this one. A merge
   * that loses its first cell takes the rule of that cell along. */
  prepareMoves(
    moves: ReferenceMoves,
    own: boolean,
    merges: readonly { readonly from: RuleCell; readonly next: Range }[] = [],
    detach = false,
  ): () => DataValidations {
    const next = new Regions();
    let changed = false;
    for (const regions of this.#recordsOf()) {
      const [{ rule }] = regions as [Region];
      const areas = regions.map(({ range }) => range);
      const [formulas, replaced] = ruleTexts(rule);
      const parts = new RuleMoves(formulas, originOf(regions[0]!), moves, own).parts(areas, true);
      if (!parts) {
        for (const region of regions) next.set(region.range.shortRange, { ...region });
        continue;
      }
      changed = true;
      for (const { areas, cell, formulas: texts } of parts) {
        const moved = replaced(texts, cell);
        const source = areas.length > 1 ? ruleSource(areas) : undefined;
        for (const range of areas) put(next, range, moved, source);
      }
    }
    for (const { from, next: merge } of merges) {
      const region = this.#at(from);
      const { top: row, left: col } = merge;
      if (!region?.rule || moveRange(region.range, moves.lines)?.contains(row, col)) continue;
      const [formulas, replaced] = ruleTexts(region.rule);
      const cell = { row, col };
      const texts = new RuleMoves(formulas, originOf(region), moves, own).follow(from, cell);
      replace(next, new Range(row, col, row, col), replaced(texts, cell));
      changed = true;
    }
    if (detach)
      return () => {
        const copy = new DataValidations();
        copy.#regions = next;
        return copy;
      };
    return () => {
      if (changed) this.#regions.load(next.values());
      return this;
    };
  }
  /** The areas of each record that still belong together. */
  #recordsOf(): Iterable<Region[]> {
    const records = new Map<unknown, Region[]>();
    for (const [address, region] of this.#regions) {
      const { source, copied } = region;
      const key = source?.areas.has(address) && !copied ? source : address;
      const record = records.get(key);
      if (record && record[0]!.rule === region.rule) record.push(region);
      else records.set(record ? address : key, [region]);
    }
    return records.values();
  }
  #at({ row, col }: RuleCell): Region | undefined {
    const cell = new Range(row, col, row, col);
    return this.#regions.get(cell.shortRange) ?? this.#regions.near(cell)[0];
  }
  get model(): ValidationMap {
    return (this.#model ??= addressMap(this.#regions));
  }
  set model(input: Record<string, DataValidationInput | undefined>) {
    if (this.#model && input === this.#model) return;
    if (Object.prototype.toString.call(input) !== '[object Object]')
      throw new TypeError('Expected a validation map');
    const prototype = Object.getPrototypeOf(input);
    if (prototype && Object.getPrototypeOf(prototype) !== null)
      throw new TypeError('Expected a plain validation map');
    const next = new Regions();
    for (const key of Reflect.ownKeys(input)) {
      if (typeof key !== 'string') throw new TypeError('Expected a validation address');
      const range = mapRange(key);
      insertDisjoint(next, range, ...assigned(input[key], range));
    }
    this.#regions = next;
    this.#model = undefined;
  }
  /** @internal Revalidate live edits and detach arrays and dates before publication. */
  snapshot(copies?: ValidationCopies): ValidationMap {
    const result: ValidationMap = {};
    for (const [key, region] of this.#regions) {
      const rule = ownRule(region);
      result[key] = rule === undefined ? undefined : prepareRule(rule, 'snapshot', copies);
    }
    return result;
  }
  /** @internal Each rule with its areas, for a file. A record with relative
   * references that still has all its areas keeps their list. Its meaning then
   * never depends on the choice of the cell in ruleSource. */
  records(): ValidationRecord[] {
    const states = new Map<RuleSource, { missing: number; relative: boolean }>();
    for (const [key, region] of this.#regions) {
      const { source } = region;
      if (!source?.areas.has(key)) continue;
      const state = states.get(source) ?? { missing: source.areas.size, relative: false };
      state.missing--;
      state.relative ||= ownRule(region) !== region.rule;
      states.set(source, state);
    }
    const result: ValidationRecord[] = [];
    const written = new Set<RuleSource>();
    for (const [key, region] of this.#regions) {
      const { source, range } = region;
      const state = source && states.get(source);
      const whole = state?.relative && !state.missing ? source : undefined;
      if (whole && written.has(whole)) continue;
      if (whole) written.add(whole);
      result.push({
        ref: whole ? [...whole.areas].join(' ') : key,
        cell: { row: range.top, col: range.left },
        rule: region.rule && prepareRule(region.rule, 'snapshot'),
        origin: whole ? { row: range.top, col: range.left } : originOf(region),
      });
    }
    return result;
  }
}
