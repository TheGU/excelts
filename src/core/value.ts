import { internalLink } from './hyperlink.js';
import { Range } from './range.js';
import { ErrorValue, ValueType } from './enums.js';
import { copyStyle, type Font } from './style.js';

export type Editable<T> = T extends Date
  ? Date
  : T extends object
    ? { -readonly [K in keyof T]: Editable<T[K]> }
    : T;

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
export type EditableRichText = Editable<RichText>;
export type EditableRichTextValue = Editable<CellRichTextValue>;
export type LiveCellValue = Exclude<StoredCellValue, CellRichTextValue> | EditableRichTextValue;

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
  readonly shareType?: 'shared' | 'array';
  readonly ref?: string;
  readonly result?: FormulaResult;
  readonly date1904?: boolean;
}

export interface CellSharedFormulaValue {
  readonly sharedFormula: string;
  readonly formula?: never;
  readonly result?: FormulaResult;
  readonly date1904?: boolean;
}

export interface CellHyperlinkValue {
  readonly text: string;
  readonly hyperlink: string;
  readonly tooltip?: string;
}

// A direct undefined assignment clears the cell. Stored blanks always read as null.
export type CellValue = StoredCellValue | undefined;
export type StoredCellValue =
  | FormulaResult
  | CellRichTextValue
  | CellFormulaValue
  | CellSharedFormulaValue
  | CellHyperlinkValue
  | { readonly sharedString: number }
  | null;

export function checkText(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}

export function checkHyperlink(hyperlink: string, tooltip?: string): void {
  checkText(hyperlink);
  if (tooltip !== undefined) checkText(tooltip);
  if (hyperlink.startsWith('#')) internalLink(hyperlink);
  else if (!/^(?:https?:\/\/|mailto:)[^\s\p{Cc}]+$/iu.test(hyperlink) || !URL.canParse(hyperlink))
    throw new TypeError('Expected an HTTP, HTTPS or mailto link');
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

export function snapshotValue(value: CellValue): StoredCellValue {
  if (value === null || value === undefined) return null;
  if (typeof value !== 'object' || value instanceof Date) return scalar(value);
  if (
    ['sharedString', 'richText', 'error', 'formula', 'sharedFormula', 'hyperlink'].filter((key) =>
      Object.hasOwn(value, key),
    ).length !== 1
  )
    throw new TypeError('Expected a single cell value');
  if ('sharedString' in value) {
    if (!Number.isSafeInteger(value.sharedString) || value.sharedString < 0)
      throw new RangeError('Invalid shared string index');
    return Object.freeze({ sharedString: value.sharedString });
  }
  if ('richText' in value) return snapshots.has(value) ? value : richValue(value.richText);
  if ('error' in value) return checkedError(value.error);
  if ('sharedFormula' in value || 'formula' in value) {
    const { result, date1904 } = value;
    const cached =
      result === undefined
        ? undefined
        : result && typeof result === 'object' && 'error' in result
          ? checkedError(result.error)
          : scalar(result);
    const metadata = {
      ...(cached !== undefined && { result: cached }),
      ...(date1904 !== undefined && { date1904 }),
    };
    if ('sharedFormula' in value) {
      if (!Object.hasOwn(value, 'sharedFormula')) throw new TypeError('Invalid shared formula');
      const range = Range.parse(value.sharedFormula);
      if (range.count !== 1) throw new RangeError('Expected a shared formula master address');
      return Object.freeze({ sharedFormula: range.tl, ...metadata });
    }
    const { formula, shareType, ref } = value;
    checkText(formula);
    if (!formula.trim() || formula.trimStart().startsWith('=') || formula.length > 8192)
      throw new RangeError(
        'Provide a formula without a leading equals sign, up to 8192 characters',
      );
    if (shareType === undefined && ref === undefined)
      return Object.freeze({ formula, ...metadata });
    if ((shareType !== 'shared' && shareType !== 'array') || !ref)
      throw new RangeError('A shared or array formula requires a range');
    return Object.freeze({ formula, shareType, ref: Range.parse(ref).range, ...metadata });
  }
  if ('hyperlink' in value && Object.hasOwn(value, 'hyperlink') && !('formula' in value)) {
    const { text, hyperlink, tooltip } = value;
    checkText(text);
    checkHyperlink(hyperlink, tooltip);
    return Object.freeze(
      tooltip === undefined ? { text, hyperlink } : { text, hyperlink, tooltip },
    );
  }
  throw new TypeError('Expected a formula or hyperlink object');
}

// A frozen Date is still mutable through setTime and related methods.
export function readValue(value: StoredCellValue): StoredCellValue {
  if (value instanceof Date) return new Date(value);
  if (value && typeof value === 'object' && 'result' in value && value.result instanceof Date)
    return Object.freeze({ ...value, result: new Date(value.result) });
  return value;
}

// Imported cells that reference one shared-string record share one editable
// value. Inline strings have distinct records. Leave frozen records untouched
// for table comparisons, streaming output and the shared-string registry.
const liveStrings = new WeakMap<CellRichTextValue, EditableRichTextValue>();

function isRich(value: StoredCellValue): value is CellRichTextValue {
  return value !== null && typeof value === 'object' && 'richText' in value;
}

export function assignCellValue(input: CellValue): StoredCellValue {
  const stored = snapshotValue(input);
  if (isRich(stored) && stored !== input) liveStrings.set(stored, input as EditableRichTextValue);
  return stored;
}

export function liveCellValue(stored: StoredCellValue): LiveCellValue {
  if (!isRich(stored)) return readValue(stored) as LiveCellValue;
  let live = liveStrings.get(stored);
  if (!live) {
    live = structuredClone(stored) as EditableRichTextValue;
    liveStrings.set(stored, live);
  }
  return live;
}

export function captureCellValue(stored: StoredCellValue): StoredCellValue {
  if (!isRich(stored)) return readValue(stored);
  const live = liveStrings.get(stored);
  return live ? richValue(live.richText) : stored;
}

export function valueType(value: StoredCellValue): ValueType {
  if (value === null) return ValueType.Null;
  if (typeof value === 'string') return ValueType.String;
  if (typeof value === 'number') return ValueType.Number;
  if (typeof value === 'boolean') return ValueType.Boolean;
  if (value instanceof Date) return ValueType.Date;
  if ('sharedString' in value) return ValueType.SharedString;
  if ('error' in value) return ValueType.Error;
  if ('richText' in value) return ValueType.RichText;
  if ('sharedFormula' in value || 'formula' in value) return ValueType.Formula;
  return ValueType.Hyperlink;
}

export function displayText(value: StoredCellValue): string {
  if (value === null) return '';
  if (typeof value !== 'object' || value instanceof Date) return String(value);
  if ('sharedString' in value) return String(value.sharedString);
  if ('error' in value) return value.error;
  if ('richText' in value) return value.richText.map((run) => run.text).join('');
  if ('sharedFormula' in value || 'formula' in value) return displayText(value.result ?? null);
  return value.text;
}
