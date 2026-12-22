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
  formulae?: never;
  operator?: never;
}
export type DataValidation = FormulaValidation | UnrestrictedValidation;
export type DataValidationInput =
  | (Omit<FormulaValidation, 'formulae'> & { formulae: readonly ValidationFormula[] })
  | (Omit<UnrestrictedValidation, 'type'> & { type?: 'any' });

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
    if (formulae !== undefined || operator !== undefined)
      throw new RangeError('Unrestricted validation cannot have a formula or operator');
    result = { type: 'any' };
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
  rule: DataValidation;
}
export class DataValidations {
  #regions: Region[] = [];
  add(address: string, validation: DataValidationInput): DataValidation {
    const range = Range.parse(address);
    const rule = prepareRule(validation, 'live');
    this.#clear(range);
    this.#regions.push({ range, rule });
    return rule;
  }
  /** @internal Imported rectangles must be disjoint. Overlap could multiply
   * the number of stored regions well beyond the input size. */
  importRange(address: string, validation: DataValidation): void {
    const range = Range.parse(address);
    if (this.#regions.some((item) => item.range.intersects(range)))
      throw new RangeError('Overlapping validation rules');
    this.#regions.push({ range, rule: prepareRule(validation, 'snapshot') });
  }
  #clear(target: Range): void {
    if (!this.#regions.some(({ range }) => range.intersects(target))) return;
    this.#regions = this.#regions.flatMap(({ range, rule }) =>
      subtract(range, target).map((part) => ({ range: part, rule })),
    );
  }
  remove(address: string): void {
    this.#clear(Range.parse(address));
  }
  find(address: string): DataValidation | undefined {
    const target = Range.parse(address);
    const match = this.#regions.find(
      ({ range }) =>
        range.contains(target.top, target.left) && range.contains(target.bottom, target.right),
    );
    return match?.rule;
  }
  get model(): Record<string, DataValidation> {
    return Object.fromEntries(this.#regions.map(({ range, rule }) => [range.shortRange, rule]));
  }
  /** @internal Revalidate live edits and detach arrays and dates before publication. */
  snapshot(): Record<string, DataValidation> {
    return Object.fromEntries(
      this.#regions.map(({ range, rule }) => [range.shortRange, prepareRule(rule, 'snapshot')]),
    );
  }
}
