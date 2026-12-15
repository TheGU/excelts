import { ErrorValue, ValueType } from './enums.js';
import { copyStyle, type Font } from './style.js';

export interface CellErrorValue {
  readonly error: `${ErrorValue}`;
}
export interface RichText {
  readonly text: string;
  readonly font?: Font;
}
export interface CellRichTextValue {
  readonly richText: readonly RichText[];
}
export type FormulaResult = Scalar | CellErrorValue;
const errorCodes = new Set<string>(Object.values(ErrorValue));
export function checkedError(error: string): CellErrorValue {
  if (!errorCodes.has(error)) throw new RangeError('Unknown Excel error');
  return Object.freeze({ error: error as CellErrorValue['error'] });
}

const snapshots = new WeakSet<CellRichTextValue>();
export function richValue(runs: readonly RichText[]): CellRichTextValue {
  if (!Array.isArray(runs) || runs.length === 0 || runs.length > 32767)
    throw new RangeError('Invalid rich text run count');
  let length = 0;
  const richText = Array.from(runs, ({ text, font }: RichText) => {
    checkText(text);
    length += text.length;
    if (length > 32767) throw new RangeError('Rich text exceeds the cell limit');
    return Object.freeze(font ? { text, font: copyStyle({ font }).font! } : { text });
  });
  const result = Object.freeze({ richText: Object.freeze(richText) });
  snapshots.add(result);
  return result;
}

export type Scalar = string | number | boolean | Date;

export interface CellFormulaValue {
  readonly formula: string;
  readonly result?: FormulaResult;
  readonly date1904?: boolean;
}

export interface CellHyperlinkValue {
  readonly text: string;
  readonly hyperlink: string;
  readonly tooltip?: string;
}

export type CellValue =
  FormulaResult | CellRichTextValue | CellFormulaValue | CellHyperlinkValue | null;

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}

function scalar(value: Scalar): Scalar {
  if (value instanceof Date) {
    const year = value.getUTCFullYear();
    if (!Number.isFinite(year) || year < 1900 || year > 9999)
      throw new RangeError('Invalid date for Excel');
    return new Date(value);
  }
  if (typeof value === 'string') checkText(value);
  else if (typeof value !== 'boolean' && !Number.isFinite(value))
    throw new TypeError('Expected text, a finite number, a Date or a boolean');
  return value;
}

export function snapshotValue(value: CellValue): CellValue {
  if (value === null) return null;
  if (typeof value !== 'object' || value instanceof Date) return scalar(value);
  if (
    ['richText', 'error', 'formula', 'hyperlink'].filter((key) => Object.hasOwn(value, key))
      .length !== 1
  )
    throw new TypeError('Expected a single cell value');
  if ('richText' in value) return snapshots.has(value) ? value : richValue(value.richText);
  if ('error' in value) return checkedError(value.error);
  if ('formula' in value && Object.hasOwn(value, 'formula') && !('hyperlink' in value)) {
    const { formula, result } = value;
    checkText(formula);
    if (!formula.trim() || formula.trimStart().startsWith('=') || formula.length > 8192)
      throw new RangeError(
        'Provide a formula without a leading equals sign, up to 8192 characters',
      );
    const cached =
      result === undefined
        ? undefined
        : result && typeof result === 'object' && 'error' in result
          ? checkedError(result.error)
          : scalar(result);
    return Object.freeze({
      formula,
      ...(cached !== undefined && { result: cached }),
      ...(value.date1904 !== undefined && { date1904: value.date1904 }),
    });
  }
  if ('hyperlink' in value && Object.hasOwn(value, 'hyperlink') && !('formula' in value)) {
    const { text, hyperlink, tooltip } = value;
    checkText(text);
    checkText(hyperlink);
    if (tooltip !== undefined) checkText(tooltip);
    if (!/^(?:https?:\/\/|mailto:)[^\s\p{Cc}]+$/iu.test(hyperlink) || !URL.canParse(hyperlink))
      throw new TypeError('Expected an HTTP, HTTPS or mailto link');
    return Object.freeze(
      tooltip === undefined ? { text, hyperlink } : { text, hyperlink, tooltip },
    );
  }
  throw new TypeError('Expected a formula or hyperlink object');
}

// A frozen Date is still mutable through setTime and related methods.
export function readValue(value: CellValue): CellValue {
  if (value instanceof Date) return new Date(value);
  if (value && typeof value === 'object' && 'formula' in value && value.result instanceof Date)
    return Object.freeze({ ...value, result: new Date(value.result) });
  return value;
}

export function valueType(value: CellValue): ValueType {
  if (value === null) return ValueType.Null;
  if (typeof value === 'string') return ValueType.String;
  if (typeof value === 'number') return ValueType.Number;
  if (typeof value === 'boolean') return ValueType.Boolean;
  if (value instanceof Date) return ValueType.Date;
  if ('error' in value) return ValueType.Error;
  if ('richText' in value) return ValueType.RichText;
  if ('formula' in value) return ValueType.Formula;
  return ValueType.Hyperlink;
}

export function displayText(value: CellValue): string {
  if (value === null) return '';
  if (typeof value !== 'object' || value instanceof Date) return String(value);
  if ('error' in value) return value.error;
  if ('richText' in value) return value.richText.map((run) => run.text).join('');
  if ('formula' in value) return displayText(value.result ?? null);
  return value.text;
}
