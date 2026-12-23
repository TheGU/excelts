import { isClockTime, isDate, isExcelDate } from './date.js';
import { internalLink } from './hyperlink.js';
import { Range } from './range.js';
import { ErrorValue, ValueType } from './enums.js';
import { checkedFont, type Font } from './style.js';

export type Editable<T> = T extends Date
  ? Date
  : T extends object
    ? { -readonly [K in keyof T]: Editable<T[K]> }
    : T;

export interface CellErrorValue {
  error: `${ErrorValue}`;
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
export type LiveCellValue =
  | Exclude<StoredCellValue, CellRichTextValue | CellHyperlinkValue<HyperlinkLabel>>
  | EditableRichTextValue
  | CellHyperlinkValue<Editable<HyperlinkLabel>>;

// ExcelJS preserves these Excel error records even though its public enum
// and CSV inference only recognize the original seven codes.
const additionalErrors = [
  '#GETTING_DATA',
  '#SPILL!',
  '#CALC!',
  '#FIELD!',
  '#BLOCKED!',
  '#UNKNOWN!',
  '#BUSY!',
  '#CONNECT!',
] as const;
type ErrorRecord = { error: CellErrorValue['error'] | (typeof additionalErrors)[number] };
// A null cache is observable on cell.result and in a detached cell model.
export type FormulaResult = Scalar | ErrorRecord | null;
const errorCodes = new Set<string>([...Object.values(ErrorValue), ...additionalErrors]);
// Every stored error has an immutable code for type dispatch. Associate live
// caller records separately so imports and model snapshots get independent
// editable errors, even when the caller assigns a frozen object.
const errorEdits = new WeakMap<ErrorRecord, ErrorRecord | undefined>();

export function checkedError(error: string): ErrorRecord {
  if (!errorCodes.has(error)) throw new RangeError('Unknown Excel error');
  const stored = Object.freeze({ error: error as ErrorRecord['error'] });
  errorEdits.set(stored, undefined);
  return stored;
}

// One capture or restore preserves shared values across cells and results.
export interface ModelValues {
  readonly dates: WeakMap<Date, Date>;
  readonly errors: WeakMap<ErrorRecord, ErrorRecord>;
  readonly richText: ModelRichText;
}

function storeError(input: ErrorRecord, assigned: boolean, context?: ModelValues) {
  const existing = context?.errors.get(input);
  if (existing) return existing;
  const stored = checkedError(input.error);
  context?.errors.set(input, stored);
  // Bulk assignments stage validated entries before installing them. Carry
  // the original handle through that second assignment, never the snapshot.
  if (assigned) errorEdits.set(stored, errorEdits.has(input) ? errorEdits.get(input) : input);
  return stored;
}

function liveError(stored: ErrorRecord) {
  const previous = errorEdits.get(stored);
  if (previous) return previous;
  const live = { ...stored };
  errorEdits.set(stored, live);
  return live;
}

function captureError(stored: ErrorRecord) {
  const live = errorEdits.get(stored);
  return live ? checkedError(live.error) : stored;
}

const snapshots = new WeakSet<CellRichTextValue>();
function checkedRuns<T extends RichText>(
  runs: readonly RichText[],
  copy: (run: RichText) => T,
): T[] {
  if (!Array.isArray(runs) || runs.length > 32767)
    throw new RangeError('Invalid rich text run count');
  let length = 0;
  return Array.from(runs, (source: RichText) => {
    const run = copy(source);
    checkText(run.text);
    // Count repeated occurrences even when they reuse the same run.
    length += run.text.length;
    if (length > 32767) throw new RangeError('Rich text exceeds the cell limit');
    return run;
  });
}

export function richValue(runs: readonly RichText[]): CellRichTextValue {
  const richText = checkedRuns(runs, ({ text, font }) =>
    Object.freeze(font ? { text, font: checkedFont(font) } : { text }),
  );
  return richRecord(Object.freeze(richText));
}

function richRecord(richText: readonly RichText[]): CellRichTextValue {
  const result = Object.freeze({ richText });
  snapshots.add(result);
  return result;
}

// One model operation can span several sheets. Labels, run arrays and
// individual runs can each be shared independently of their contents.
export class ModelRichText {
  readonly #labels = new WeakMap<CellRichTextValue, EditableRichTextValue>();
  readonly #arrays = new WeakMap<readonly RichText[], EditableRichText[]>();
  readonly #runs = new WeakMap<RichText, EditableRichText>();
  readonly #restored = new WeakMap<CellRichTextValue, CellRichTextValue>();
  readonly #storedRuns = new WeakMap<readonly RichText[], readonly RichText[]>();
  constructor(private readonly copyFont: (source: Font) => Editable<Font>) {}

  #copy(input: CellRichTextValue): EditableRichTextValue {
    const previous = this.#labels.get(input);
    if (previous) return previous;
    const runs = input.richText;
    let richText = this.#arrays.get(runs);
    if (!richText) {
      richText = checkedRuns(runs, (source) => {
        const existing = this.#runs.get(source);
        if (existing) return existing;
        const { text, font } = source;
        const run = font ? { text, font: this.copyFont(font) } : { text };
        this.#runs.set(source, run);
        return run;
      });
      this.#arrays.set(runs, richText);
    }
    const label = { richText };
    this.#labels.set(input, label);
    return label;
  }

  capture(stored: StoredCellValue): EditableRichTextValue {
    if (!isRich(stored)) throw new TypeError('Expected rich text');
    // An unopened shared string already has a stable record identity.
    return this.#copy(liveStrings.get(stored) ?? stored);
  }

  restore(input: CellRichTextValue): CellRichTextValue {
    const previous = this.#restored.get(input);
    if (previous) return previous;
    const live = this.#copy(input);
    // Distinct wrappers can replace their arrays independently. Reuse the
    // frozen runs without turning those wrappers into one shared label.
    const existing = this.#storedRuns.get(live.richText);
    const stored = existing ? richRecord(existing) : richValue(live.richText);
    if (!existing) this.#storedRuns.set(live.richText, stored.richText);
    liveStrings.set(stored, live);
    this.#restored.set(input, stored);
    return stored;
  }
}

export type Scalar = string | number | boolean | Date;

export interface CellFormulaValue {
  formula: string;
  shareType?: 'shared' | 'array';
  ref?: string;
  result?: FormulaResult;
  date1904?: boolean;
}

export interface CellSharedFormulaValue {
  sharedFormula: string;
  /** An explicit expression takes precedence over the shared link. */
  readonly formula?: string;
  result?: FormulaResult;
  date1904?: boolean;
}

export type HyperlinkLabel = Scalar | ErrorRecord | CellRichTextValue;

// Identify a supported underlying cell kind before validating its contents.
// Do not recursively accept another link, a formula or an unresolved index.
export function isHyperlinkLabel(value: unknown): value is HyperlinkLabel {
  if (!value || typeof value !== 'object')
    return typeof value === 'string' || typeof value === 'boolean' || Number.isFinite(value);
  if (Array.isArray(value)) return false;
  if (
    'hyperlink' in value ||
    'formula' in value ||
    'sharedFormula' in value ||
    'sharedString' in value
  )
    return false;
  if (isDate(value)) return !('richText' in value || 'error' in value);
  return (
    (Object.hasOwn(value, 'richText') && !('error' in value)) ||
    (Object.hasOwn(value, 'error') && !('richText' in value))
  );
}

export interface CellHyperlinkValue<T extends HyperlinkLabel = string> {
  text: T;
  hyperlink: string;
  tooltip?: string;
}

// A direct undefined assignment clears the cell. Stored blanks always read as null.
export type CellValue = StoredCellValue | undefined;

// A dynamic input must accept arbitrary elements of the expected shape.
// Inferred arrays with known element types use the ordinary overload instead.
export type DynamicArray<T extends readonly unknown[], Element = unknown> = Element[] extends T
  ? T
  : never;

export type StoredCellValue =
  | FormulaResult
  | CellRichTextValue
  | CellFormulaValue
  | CellSharedFormulaValue
  | CellHyperlinkValue<HyperlinkLabel>
  | { readonly sharedString: number };

// Classify stored formulas by their expression. A shared address alone requires translation.
export function isFormulaFollower(
  value: object,
): value is CellSharedFormulaValue & { formula?: never } {
  return 'sharedFormula' in value && !('formula' in value);
}
export function isFormulaMaster(value: object): value is CellFormulaValue {
  return 'formula' in value && typeof value.formula === 'string';
}

// The caller has verified that the entire group moves or is copied.
// Only coordinates change. Preserve expression text and cached results.
export function offsetFormulaGroup(value: CellValue, rows: number, columns: number): CellValue {
  if (value && typeof value === 'object') {
    if (isFormulaFollower(value))
      return { ...value, sharedFormula: Range.parse(value.sharedFormula).offset(rows, columns).tl };
    if (isFormulaMaster(value) && value.ref)
      return { ...value, ref: Range.parse(value.ref).offset(rows, columns).range };
  }
  return value;
}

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

// A validation bound may have been copied before the cell. Validate the
// cell's narrower calendar limits even when it shares that existing copy.
function checkedDate(input: Date, context?: ModelValues): Date {
  const previous = context?.dates.get(input);
  const date = previous ?? new Date(input);
  if (!isExcelDate(date) && !isClockTime(date.getTime()))
    throw new RangeError('Invalid date for Excel');
  if (!previous) context?.dates.set(input, date);
  return date;
}

function scalar(value: Scalar, assigned: boolean, context?: ModelValues): Scalar {
  if (isDate(value)) {
    const copy = checkedDate(value, context);
    return assigned ? value : copy;
  }
  if (typeof value === 'string') checkText(value);
  else if (typeof value !== 'boolean' && !Number.isFinite(value))
    throw new TypeError('Expected text, a finite number, a Date or a boolean');
  return value;
}

// Table columns can hold a cached result before a formula is selected.
export function storeFormulaResult(
  result: FormulaResult,
  assigned = false,
  context?: ModelValues,
): FormulaResult {
  if (result === null) return null;
  return isError(result)
    ? storeError(result, assigned, context)
    : scalar(result, assigned, context);
}

export function snapshotValue(value: CellValue, context?: ModelValues): StoredCellValue {
  return storeValue(value, false, context);
}

function checkFormula(formula: string): void {
  checkText(formula);
  if (!formula.trim() || formula.trimStart().startsWith('=') || formula.length > 8192)
    throw new RangeError('Provide a formula without a leading equals sign, up to 8192 characters');
}

function storeRich(input: CellRichTextValue, assigned: boolean, context?: ModelValues) {
  if (context) return context.richText.restore(input);
  if (snapshots.has(input)) return input;
  const stored = richValue(input.richText);
  if (assigned) liveStrings.set(stored, input as EditableRichTextValue);
  return stored;
}

function storeLabel(
  input: HyperlinkLabel,
  assigned: boolean,
  context?: ModelValues,
): HyperlinkLabel {
  if (isRich(input)) return storeRich(input, assigned, context);
  if (isError(input)) return storeError(input, assigned, context);
  return scalar(input, assigned, context);
}

function storeValue(value: CellValue, assigned: boolean, context?: ModelValues): StoredCellValue {
  if (value === null || value === undefined) return null;
  if (typeof value !== 'object' || isDate(value)) return scalar(value, assigned, context);
  const hasFormula = Object.hasOwn(value, 'formula') || Object.hasOwn(value, 'sharedFormula');
  const otherKinds = ['sharedString', 'richText', 'error', 'hyperlink'].filter((key) =>
    Object.hasOwn(value, key),
  );
  if (otherKinds.length + Number(hasFormula) !== 1)
    throw new TypeError('Expected a single cell value');
  if ('sharedString' in value) {
    if (!Number.isSafeInteger(value.sharedString) || value.sharedString < 0)
      throw new RangeError('Invalid shared string index');
    return Object.freeze({ sharedString: value.sharedString });
  }
  if ('richText' in value) return storeRich(value, assigned, context);
  if ('error' in value) return storeError(value, assigned, context);
  if ('sharedFormula' in value || 'formula' in value) {
    const { result, date1904 } = value;
    if (date1904 !== undefined && typeof date1904 !== 'boolean')
      throw new TypeError('Invalid formula date system');
    const cached = result === undefined ? undefined : storeFormulaResult(result, assigned, context);
    const metadata = {
      ...(cached !== undefined && { result: cached }),
      ...(date1904 !== undefined && { date1904 }),
    };
    if ('sharedFormula' in value) {
      if (!Object.hasOwn(value, 'sharedFormula')) throw new TypeError('Invalid shared formula');
      const range = Range.parse(value.sharedFormula);
      if (range.count !== 1) throw new RangeError('Expected a shared formula master address');
      if ('shareType' in value || 'ref' in value)
        throw new TypeError('Unexpected group metadata on a shared formula link');
      const formula = Object.hasOwn(value, 'formula') ? value.formula : undefined;
      if (formula !== undefined) checkFormula(formula);
      return Object.freeze({
        sharedFormula: range.tl,
        ...(formula !== undefined && { formula }),
        ...metadata,
      });
    }
    const { formula, shareType, ref } = value;
    checkFormula(formula);
    if (shareType === undefined && ref === undefined)
      return Object.freeze({ formula, ...metadata });
    if ((shareType !== 'shared' && shareType !== 'array') || !ref)
      throw new RangeError('A shared or array formula requires a range');
    return Object.freeze({ formula, shareType, ref: Range.parseCorners(ref).range, ...metadata });
  }
  if ('hyperlink' in value && Object.hasOwn(value, 'hyperlink') && !('formula' in value)) {
    const { text: label, hyperlink, tooltip } = value;
    if (!isHyperlinkLabel(label)) throw new TypeError('Unsupported hyperlink label');
    const text = storeLabel(label, assigned, context);
    checkHyperlink(hyperlink, tooltip);
    return Object.freeze(
      tooltip === undefined ? { text, hyperlink } : { text, hyperlink, tooltip },
    );
  }
  throw new TypeError('Expected a formula or hyperlink object');
}

// Getters copy the formula wrapper, keeping the editable result inside.
export function readLiveValue(value: StoredCellValue): StoredCellValue {
  if (isDate(value)) return value;
  if (
    value &&
    typeof value === 'object' &&
    ('hyperlink' in value || 'formula' in value || 'sharedFormula' in value)
  )
    return { ...value };
  return value;
}

// Table drafts and CSV callbacks must not mutate an existing snapshot.
export function readValue(value: StoredCellValue): StoredCellValue {
  if (isDate(value)) return new Date(value);
  if (value && typeof value === 'object' && 'result' in value && isDate(value.result))
    return { ...value, result: new Date(value.result) };
  if (value && typeof value === 'object' && 'hyperlink' in value && isDate(value.text))
    return { ...value, text: new Date(value.text) };
  return readLiveValue(value);
}

// Imported cells that reference one shared-string record share one editable
// value. Inline strings have distinct records. Leave frozen records untouched
// for table comparisons, streaming output and the shared-string registry.
const liveStrings = new WeakMap<CellRichTextValue, EditableRichTextValue>();

function isRich(value: StoredCellValue): value is CellRichTextValue {
  return value !== null && typeof value === 'object' && 'richText' in value;
}

export function assignCellValue(input: CellValue): StoredCellValue {
  return storeValue(input, true);
}

export function liveCellValue(stored: StoredCellValue): LiveCellValue {
  if (isDate(stored)) return stored;
  if (stored && typeof stored === 'object') {
    if ('hyperlink' in stored) {
      const { text } = stored;
      return {
        ...stored,
        text: isRich(text) ? liveRich(text) : isError(text) ? liveError(text) : text,
      };
    }
    if ('error' in stored) return liveError(stored);
    if ('result' in stored && isError(stored.result))
      return { ...stored, result: liveError(stored.result) };
  }
  if (!isRich(stored)) return readLiveValue(stored) as LiveCellValue;
  return liveRich(stored);
}

function liveRich(stored: CellRichTextValue) {
  let live = liveStrings.get(stored);
  if (!live) {
    live = structuredClone(stored) as EditableRichTextValue;
    liveStrings.set(stored, live);
  }
  return live;
}

function isError(value: FormulaResult | undefined): value is ErrorRecord {
  return value !== null && typeof value === 'object' && !isDate(value) && 'error' in value;
}

function modelError(stored: ErrorRecord, context: ModelValues): ErrorRecord {
  const source = errorEdits.get(stored) ?? stored;
  const previous = context.errors.get(source);
  if (previous) return previous;
  const copy = { ...captureError(stored) };
  context.errors.set(source, copy);
  return copy;
}

// Capture direct values and cached results with the same identity maps.
export function captureModelValue(
  stored: StoredCellValue,
  context: ModelValues,
): Editable<StoredCellValue> {
  if (!stored || typeof stored !== 'object') return stored;
  if (isDate(stored)) return checkedDate(stored, context);
  if ('hyperlink' in stored) {
    const { text } = stored;
    if (isRich(text)) return { ...stored, text: context.richText.capture(text) };
    if (isError(text)) return { ...stored, text: modelError(text, context) };
    return { ...stored, text: isDate(text) ? checkedDate(text, context) : text };
  }
  if ('result' in stored && isDate(stored.result))
    return { ...stored, result: checkedDate(stored.result, context) };
  if (isRich(stored)) return context.richText.capture(stored);
  if ('error' in stored) return modelError(stored, context);
  if ('result' in stored && isError(stored.result))
    return { ...stored, result: modelError(stored.result, context) };
  return structuredClone(stored);
}

export function captureCellValue(stored: StoredCellValue): StoredCellValue {
  if (!stored || typeof stored !== 'object') return stored;
  if (isDate(stored)) return checkedDate(stored);
  if ('hyperlink' in stored && typeof stored.text === 'object') {
    const { text } = stored;
    const captured = isRich(text)
      ? captureRich(text)
      : isError(text)
        ? captureError(text)
        : checkedDate(text);
    return Object.freeze({ ...stored, text: captured });
  }
  if ('error' in stored) return captureError(stored);
  if ('result' in stored) {
    if (isError(stored.result))
      return Object.freeze({ ...stored, result: captureError(stored.result) });
    if (isDate(stored.result))
      return Object.freeze({ ...stored, result: checkedDate(stored.result) });
  }
  if (!isRich(stored)) return stored;
  return captureRich(stored);
}

function captureRich(stored: CellRichTextValue) {
  const live = liveStrings.get(stored);
  return live ? richValue(live.richText) : stored;
}

export function valueType(value: StoredCellValue): ValueType {
  if (value === null) return ValueType.Null;
  if (typeof value === 'string') return ValueType.String;
  if (typeof value === 'number') return ValueType.Number;
  if (typeof value === 'boolean') return ValueType.Boolean;
  if (isDate(value)) return ValueType.Date;
  if ('sharedString' in value) return ValueType.SharedString;
  if ('error' in value) return ValueType.Error;
  if ('richText' in value) return ValueType.RichText;
  if ('sharedFormula' in value || 'formula' in value) return ValueType.Formula;
  return ValueType.Hyperlink;
}

export function displayText(value: StoredCellValue): string {
  if (value === null) return '';
  if (typeof value !== 'object' || isDate(value)) return String(value);
  if ('sharedString' in value) return String(value.sharedString);
  if ('error' in value) return value.error;
  if ('richText' in value) return value.richText.map((run) => run.text).join('');
  if ('sharedFormula' in value || 'formula' in value) return displayText(value.result ?? null);
  return displayText(value.text);
}
