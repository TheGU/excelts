import { looseFlag } from './loose.js';
import { isDate } from './date.js';
import { Range } from './range.js';
import { RangeIndex } from './range-index.js';
import { subtract } from './regions.js';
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

interface Region {
  range: Range;
  rule: DataValidation | undefined;
}
// Regions are disjoint. One without its own entry for a cell can hold that cell
// only in a larger area, so setting one rule per cell skips the other cells.
class Regions extends Map<string, Region> {
  readonly #areas = new RangeIndex<Range>();
  readonly #cells = new RangeIndex<Range>();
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
  /** The regions that share a cell with this range. A single cell with its own
   * entry is left out. */
  near(range: Range): Region[] {
    const areas = this.#areas.find(range);
    const found = range.count > 1 ? areas.concat(this.#cells.find(range)) : areas;
    return found.map((item) => this.get(item.shortRange)!);
  }
}
type ValidationMap = Record<string, DataValidation | undefined>;

function put(regions: Regions, range: Range, rule: DataValidation | undefined): void {
  regions.set(range.shortRange, { range, rule });
}

// Maintain disjoint rectangles. Clearing a cell inside a larger region creates
// an exception without allocating the other cells or adding a redundant rule.
function replace(regions: Regions, range: Range, rule: DataValidation | undefined): void {
  if (!regions.has(range.shortRange)) {
    let split = false;
    for (const current of regions.near(range)) {
      regions.delete(current.range.shortRange);
      for (const part of subtract(current.range, range)) put(regions, part, current.rule);
      split = true;
    }
    if (split && !rule) return;
  }
  put(regions, range, rule);
}

function insertDisjoint(regions: Regions, range: Range, rule: DataValidation | undefined) {
  if (regions.has(range.shortRange) || regions.near(range).length)
    throw new RangeError('Overlapping validation rules');
  put(regions, range, rule);
}

function mapRange(key: PropertyKey): Range {
  if (typeof key !== 'string') throw new TypeError('Expected a validation address');
  const range = Range.parse(key);
  if (key !== range.shortRange) throw new RangeError('Expected a canonical validation address');
  return range;
}

// Keep one index for lookup and enumeration. A held view captures its original
// index, so replacing the entire model detaches the old view without copying it.
function addressMap(regions: Regions): ValidationMap {
  return new Proxy<ValidationMap>(
    {},
    {
      get(target, key, receiver) {
        if (typeof key === 'string' && regions.has(key)) return regions.get(key)?.rule;
        return Reflect.get(target, key, receiver);
      },
      has(target, key) {
        return (typeof key === 'string' && regions.has(key)) || Reflect.has(target, key);
      },
      ownKeys: () => Array.from(regions.keys()),
      getOwnPropertyDescriptor(_target, key) {
        const region = typeof key === 'string' ? regions.get(key) : undefined;
        if (!region) return undefined;
        return { value: region.rule, configurable: true, enumerable: true, writable: true };
      },
      set(_target, key, value: DataValidationInput | undefined) {
        const range = mapRange(key);
        replace(regions, range, value === undefined ? undefined : prepareRule(value, 'live'));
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

export class DataValidations {
  #regions = new Regions();
  #model: ValidationMap | undefined;
  add(address: string, validation: DataValidationInput): DataValidation {
    const range = Range.parse(address);
    const rule = prepareRule(validation, 'live');
    replace(this.#regions, range, rule);
    return rule;
  }
  /** @internal A later XLSX record wins over the cells it shares with an
   * earlier one, as in ExcelJS. Returns how many extra pieces that left, so
   * the reader can bound the growth. */
  loadRange(address: string, validation: DataValidation, copies: ValidationCopies): number {
    const range = Range.parseCorners(address);
    const rule = prepareRule(validation, 'snapshot', copies);
    const before = this.#regions.size;
    replace(this.#regions, range, rule);
    return Math.max(0, this.#regions.size - before - 1);
  }
  /** @internal Rectangles of one model must be disjoint. */
  importRange(
    address: string,
    validation: DataValidation | undefined,
    copies?: ValidationCopies,
  ): void {
    insertDisjoint(
      this.#regions,
      Range.parseCorners(address),
      validation === undefined ? undefined : prepareRule(validation, 'snapshot', copies),
    );
  }
  remove(address: string): void {
    replace(this.#regions, Range.parse(address), undefined);
  }
  find(address: string): DataValidation | undefined {
    const exact = this.#regions.get(address);
    if (exact) return exact.rule;
    const target = Range.parse(address);
    for (const { range, rule } of this.#regions.near(target))
      if (range.contains(target.top, target.left) && range.contains(target.bottom, target.right))
        return rule;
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
    const { range, rule } = region;
    if (merge.contains(range.tl) && merge.contains(range.br))
      this.#regions.delete(range.shortRange);
    else if (range.contains(to)) return;
    replace(this.#regions, range.range === merge.range ? next : Range.parse(to), rule);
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
      const value = input[key];
      insertDisjoint(next, range, value === undefined ? undefined : prepareRule(value, 'live'));
    }
    this.#regions = next;
    this.#model = undefined;
  }
  /** @internal Revalidate live edits and detach arrays and dates before publication. */
  snapshot(copies?: ValidationCopies): ValidationMap {
    const result: ValidationMap = {};
    for (const [key, { rule }] of this.#regions)
      result[key] = rule === undefined ? undefined : prepareRule(rule, 'snapshot', copies);
    return result;
  }
}
