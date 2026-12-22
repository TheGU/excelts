import { Range } from './range.js';
import { subtract } from './regions.js';
import { checkText } from './value.js';

const kinds = ['list', 'whole', 'decimal', 'date', 'textLength', 'custom'] as const;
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
type ValidationFormula = string | number | Date;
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
interface FormulaValidation extends ValidationOptions {
  type: (typeof kinds)[number];
  formulae: ValidationFormula[];
  operator?: DataValidationOperator;
}
interface UnrestrictedValidation extends ValidationOptions {
  type: 'any';
  formulae?: [];
  operator?: never;
}
export type DataValidation = FormulaValidation | UnrestrictedValidation;
export type DataValidationInput =
  | (Omit<FormulaValidation, 'formulae'> & { formulae: readonly ValidationFormula[] })
  | (ValidationOptions & { type?: 'any'; formulae?: readonly []; operator?: never });

export const validationFlags = ['allowBlank', 'showErrorMessage', 'showInputMessage'] as const;
export const validationText = [
  'error',
  'errorTitle',
  'errorStyle',
  'prompt',
  'promptTitle',
] as const;

function prepareRule(rule: DataValidationInput, mode: 'live' | 'snapshot'): DataValidation {
  if (!rule || typeof rule !== 'object' || Array.isArray(rule))
    throw new TypeError('Expected a validation rule');
  const { type, operator, formulae } = rule;
  let result: DataValidation;
  if (type === 'any' || type === undefined) {
    if (
      operator !== undefined ||
      (formulae !== undefined && (!Array.isArray(formulae) || formulae.length !== 0))
    )
      throw new RangeError('Unrestricted validation cannot have a formula or operator');
    result = formulae === undefined ? { type: 'any' } : { type: 'any', formulae: [] };
  } else {
    if (!kinds.includes(type) || (operator !== undefined && !operators.includes(operator)))
      throw new RangeError('Invalid validation type or operator');
    const single = type === 'list' || type === 'custom';
    const needsPair = !single && (!operator || operator === 'between' || operator === 'notBetween');
    if (!Array.isArray(formulae) || formulae.length !== (needsPair ? 2 : 1))
      throw new RangeError('Invalid validation formula count');
    result = {
      type,
      formulae: Array.from(formulae, (value: string | number | Date) => {
        if (typeof value === 'string') {
          checkText(value);
          if (!value) throw new RangeError('Empty validation formula');
          return value;
        }
        if (typeof value === 'number' && Number.isFinite(value)) return value;
        if (type === 'date' && value instanceof Date && Number.isFinite(value.getTime()))
          return new Date(value);
        throw new TypeError('Invalid validation formula');
      }),
    };
    if (!single) result.operator = operator ?? 'between';
  }
  for (const key of validationFlags) {
    const value = rule[key];
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError('Invalid validation flag');
    result[key] = value;
  }
  for (const key of validationText) {
    const value = rule[key];
    if (value === undefined) continue;
    checkText(value);
    result[key] = value;
  }
  // Retain ordinary caller records after validation. Frozen inputs need an editable copy.
  if (
    mode === 'live' &&
    type !== undefined &&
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
type Regions = Map<string, Region>;
type ValidationMap = Record<string, DataValidation | undefined>;

function put(regions: Regions, range: Range, rule: DataValidation | undefined): void {
  regions.set(range.shortRange, { range, rule });
}

// Maintain disjoint rectangles. Clearing a cell inside a larger region creates
// an exception without allocating the other cells or adding a redundant rule.
function replace(regions: Regions, range: Range, rule: DataValidation | undefined): void {
  if (!regions.has(range.shortRange)) {
    let split = false;
    for (const [key, current] of regions) {
      if (!current.range.intersects(range)) continue;
      regions.delete(key);
      for (const part of subtract(current.range, range)) put(regions, part, current.rule);
      split = true;
    }
    if (split && !rule) return;
  }
  put(regions, range, rule);
}

function insertDisjoint(regions: Regions, range: Range, rule: DataValidation | undefined) {
  for (const current of regions.values())
    if (current.range.intersects(range)) throw new RangeError('Overlapping validation rules');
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
  #regions: Regions = new Map();
  #model: ValidationMap | undefined;
  add(address: string, validation: DataValidationInput): DataValidation {
    const range = Range.parse(address);
    const rule = prepareRule(validation, 'live');
    replace(this.#regions, range, rule);
    return rule;
  }
  /** @internal Imported rectangles must be disjoint. Overlap could multiply
   * the number of stored regions well beyond the input size. */
  importRange(address: string, validation: DataValidation | undefined): void {
    insertDisjoint(
      this.#regions,
      Range.parse(address),
      validation === undefined ? undefined : prepareRule(validation, 'snapshot'),
    );
  }
  remove(address: string): void {
    replace(this.#regions, Range.parse(address), undefined);
  }
  find(address: string): DataValidation | undefined {
    const exact = this.#regions.get(address);
    if (exact) return exact.rule;
    const target = Range.parse(address);
    for (const { range, rule } of this.#regions.values())
      if (range.contains(target.top, target.left) && range.contains(target.bottom, target.right))
        return rule;
    return undefined;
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
    const next: Regions = new Map();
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
  snapshot(): ValidationMap {
    const result: ValidationMap = {};
    for (const [key, { rule }] of this.#regions)
      result[key] = rule === undefined ? undefined : prepareRule(rule, 'snapshot');
    return result;
  }
}
