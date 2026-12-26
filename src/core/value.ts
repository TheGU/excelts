import { hasField } from './loose.js';
import { isDate } from './date.js';
import { Range } from './range.js';
import { ErrorValue, ValueType } from './enums.js';
import { copySource, isForeign, type PictureBook } from './loaded-pictures.js';
import { checkedFont, type Font } from './style.js';

export type Editable<T> = T extends Date
  ? Date
  : T extends object
    ? { -readonly [K in keyof T]: Editable<T[K]> }
    : T;

/** A registered picture that a cell holds as its content. */
export interface CellImage {
  imageId: number;
  altText?: string;
}
export interface CellErrorValue {
  error: `${ErrorValue}`;
  /** A picture in the cell. Excel stores it on a `#VALUE!` error. Not part of ExcelJS. */
  image?: CellImage;
}
/** An assignment of a picture can leave out the error. Not part of ExcelJS. */
export interface CellImageValue {
  image: CellImage;
  error?: '#VALUE!';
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
  | Exclude<StoredCellValue, CellRichTextValue | CellHyperlinkValue<HyperlinkLabel> | JsonValue>
  | EditableRichTextValue
  | CellHyperlinkValue<Editable<HyperlinkLabel>>;

// ExcelJS preserves these Excel error records even though its public enum
// and CSV inference only recognize the original seven codes.
type AdditionalError =
  | '#GETTING_DATA'
  | '#SPILL!'
  | '#CALC!'
  | '#FIELD!'
  | '#BLOCKED!'
  | '#UNKNOWN!'
  | '#BUSY!'
  | '#CONNECT!';
type ErrorRecord = { error: CellErrorValue['error'] | AdditionalError; image?: CellImage };
// A null cache is observable on cell.result and in a detached cell model.
export type FormulaResult = Scalar | ErrorRecord | null;
// Excel keeps adding codes, such as #PYTHON!. Accept any text of that form.
function isErrorCode(text: string): boolean {
  return (
    typeof text === 'string' &&
    text.startsWith('#') &&
    text.length <= 32767 &&
    text.isWellFormed() &&
    !/[\0-\x08\v\f\x0E-\x1F\uFFFE\uFFFF]/.test(text)
  );
}
// Every stored error has an immutable code for type dispatch. Associate live
// caller records separately so imports and model snapshots get independent
// editable errors, even when the caller assigns a frozen object.
const errorEdits = new WeakMap<ErrorRecord, ErrorRecord | undefined>();

export function checkedAltText(value: unknown): string | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'string') throw new TypeError('Expected image alternative text');
  checkText(value);
  return value;
}

// The workbook checks that the picture exists, where the value enters a sheet.
function checkedImage(input: CellImage): CellImage {
  if (!input || typeof input !== 'object' || Array.isArray(input))
    throw new TypeError('Expected a cell picture');
  const { imageId } = input;
  // As with addImage of a sheet, the text of an ID will do.
  const id = Number(imageId);
  if (!Number.isSafeInteger(id) || id < 0 || String(id) !== String(imageId))
    throw new RangeError('Unknown workbook image');
  const altText = checkedAltText(input.altText);
  return copySource(
    input,
    Object.freeze({ imageId: id, ...(altText !== undefined && { altText }) }),
  );
}

export function checkedError(error: string, image?: CellImage): ErrorRecord {
  if (!isErrorCode(error)) throw new RangeError('Unknown Excel error');
  const held = image ?? undefined;
  if (held !== undefined && error !== '#VALUE!')
    throw new RangeError('A cell with a picture holds the #VALUE! error');
  const stored = Object.freeze({
    error: error as ErrorRecord['error'],
    ...(held !== undefined && { image: checkedImage(held) }),
  });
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
  const stored = checkedError(input.error, input.image);
  context?.errors.set(input, stored);
  // Bulk assignments stage validated entries before installing them. Carry
  // the original handle through that second assignment, never the snapshot.
  if (assigned) errorEdits.set(stored, errorEdits.has(input) ? errorEdits.get(input) : input);
  return stored;
}

function liveError(stored: ErrorRecord) {
  const previous = errorEdits.get(stored);
  if (previous) return previous;
  const live = copyError(stored);
  errorEdits.set(stored, live);
  return live;
}

function copyError(stored: ErrorRecord): ErrorRecord {
  const { image } = stored;
  return { ...stored, ...(image && { image: copySource(image, { ...image }) }) };
}

function captureError(stored: ErrorRecord) {
  const live = errorEdits.get(stored);
  return live ? checkedError(live.error, live.image) : stored;
}

/** The picture of a cell. A link can have a picture cell as its text. */
export function cellImage(value: StoredCellValue): CellImage | undefined {
  if (!value || typeof value !== 'object') return undefined;
  if ('error' in value) return value.image;
  if (!('hyperlink' in value)) return undefined;
  const { text } = value;
  return text && typeof text === 'object' && 'error' in text ? text.image : undefined;
}

type CellBook = PictureBook & { checkImage(id: number): unknown };

/** The value, or its plain error if it has a loaded picture of another workbook. The error is all
 * that ExcelJS copies. */
export function ownValue<T>(value: T, book: PictureBook): T {
  const image = cellImage(value as StoredCellValue);
  if (!image || !isForeign(image, book)) return value;
  const plain = checkedError('#VALUE!');
  const linked = typeof value === 'object' && value !== null && 'hyperlink' in value;
  return (linked ? Object.freeze({ ...value, text: plain }) : plain) as T;
}

/** Copies rows of values. Their loaded pictures still know where they come from. */
export function cloneValues(rows: StoredCellValue[][]): StoredCellValue[][] {
  const copy = structuredClone(rows);
  for (const [i, row] of rows.entries())
    row.forEach((value, col) => {
      const image = cellImage(value);
      if (image) copySource(image, cellImage(copy[i]![col]!)!);
    });
  return copy;
}

/** Refuse a value whose picture the workbook does not hold. */
export function checkCellImage(value: StoredCellValue, book: CellBook): StoredCellValue {
  const own = ownValue(value, book);
  const image = cellImage(own);
  if (image) book.checkImage(image.imageId);
  return own;
}

const snapshots = new WeakSet<CellRichTextValue>();
// ExcelJS writes the digits of a numeric run.
function runText(text: string): string {
  return Number.isFinite(text) ? String(text) : text;
}

function checkedRuns<T extends RichText>(
  runs: readonly RichText[],
  copy: (run: RichText) => T,
): T[] {
  if (!Array.isArray(runs) || runs.length > 32767)
    throw new RangeError('Invalid rich text run count');
  let length = 0;
  return Array.from(runs, (source: RichText) => {
    const run = copy(source);
    checkContent(run.text);
    // Count repeated occurrences even when they reuse the same run.
    length += run.text.length;
    if (length > 32767) throw new RangeError('Rich text exceeds the cell limit');
    return run;
  });
}

export function richValue(runs: readonly RichText[]): CellRichTextValue {
  const richText = checkedRuns(runs, ({ text, font }) =>
    Object.freeze(
      font ? { text: runText(text), font: checkedFont(font) } : { text: runText(text) },
    ),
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
        const run = font
          ? { text: runText(text), font: this.copyFont(font) }
          : { text: runText(text) };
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
  /** An array formula that spills, as Excel creates it since 365. Without this
   * Excel shows a fixed `{=...}` array. Not part of ExcelJS. */
  dynamic?: boolean;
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
    (hasField(value, 'richText') && !('error' in value)) ||
    (hasField(value, 'error') && !('richText' in value))
  );
}

/** A linked formula also has the formula fields. Its text always repeats the result. */
export interface CellHyperlinkValue<T extends HyperlinkLabel = string> {
  text: T;
  hyperlink: string;
  tooltip?: string;
}

const kindKeys = [
  'formula',
  'sharedFormula',
  'sharedString',
  'richText',
  'error',
  'hyperlink',
] as const;
type KindKeys = (typeof kindKeys)[number];
export type JsonData =
  | string
  | number
  | boolean
  | Date
  | null
  | undefined
  | readonly JsonData[]
  | { readonly [key: string]: JsonData };
/** A record without a recognized key is stored as JSON text, as in ExcelJS. */
export type CellJsonValue = { readonly [key: string]: JsonData } & {
  readonly [K in KindKeys]?: never;
};

// The text is fixed at assignment and written to files. As in ExcelJS, the cell
// getter returns the caller's object.
export class JsonValue {
  constructor(
    readonly raw: object,
    readonly text: string,
  ) {
    Object.freeze(this);
  }
}

function storeJson(raw: object): JsonValue {
  let text: string | undefined;
  let cause: unknown;
  try {
    // JSON.stringify would silently drop these.
    text = JSON.stringify(raw, (_key, item: unknown) => {
      if (typeof item === 'function' || typeof item === 'symbol')
        throw new TypeError(`Unsupported ${typeof item}`);
      return item;
    });
  } catch (error) {
    cause = error;
  }
  if (text === undefined)
    throw new TypeError('Cell value cannot be represented as JSON', { cause });
  checkText(text);
  return new JsonValue(raw, text);
}

// A direct undefined assignment clears the cell. Stored blanks always read as null.
export type CellValue = StoredCellValue | CellImageValue | CellJsonValue | undefined;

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
  | { readonly sharedString: number }
  | JsonValue;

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

/** Cell text, rich text, notes and headers can hold half a surrogate pair.
 * Writers encode U+FFFD for it, as ExcelJS does. */
export function checkContent(value: string): void {
  if (typeof value !== 'string') throw new TypeError('Expected a string');
  if (value.length > 32_767) throw new RangeError('Cell text exceeds 32,767 characters');
}

/** Names, keys, formulas and targets must be well formed. */
export function checkText(value: string): void {
  checkContent(value);
  if (!value.isWellFormed()) throw new TypeError('Cell text contains an unpaired surrogate');
}

export function checkHyperlink(hyperlink: string, tooltip?: string): void {
  checkText(hyperlink);
  if (tooltip !== undefined) checkText(tooltip);
  // A target is stored as given. Applications that render links must check schemes.
  if (!hyperlink || /[\0-\x08\v\f\x0E-\x1F\uFFFE\uFFFF]/.test(hyperlink))
    throw new TypeError('Expected a nonempty link without XML control characters');
}

// A validation bound may have been copied before the cell. Validate the
// cell's narrower calendar limits even when it shares that existing copy.
function checkedDate(input: Date, context?: ModelValues): Date {
  const previous = context?.dates.get(input);
  const date = previous ?? new Date(input);
  // Like ExcelJS, keep years Excel cannot display. Their serials are valid numbers.
  if (!Number.isFinite(date.getTime())) throw new RangeError('Invalid date for Excel');
  if (!previous) context?.dates.set(input, date);
  return date;
}

function scalar(value: Scalar, assigned: boolean, context?: ModelValues): Scalar {
  if (isDate(value)) {
    const copy = checkedDate(value, context);
    return assigned ? value : copy;
  }
  if (typeof value === 'string') checkContent(value);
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
  if (isError(result) && (result.image ?? undefined) !== undefined)
    throw new TypeError('A formula result cannot hold a picture');
  return isError(result)
    ? storeError(result, assigned, context)
    : scalar(result, assigned, context);
}

export function snapshotValue(value: CellValue, context?: ModelValues): StoredCellValue {
  return storeValue(value, false, context);
}

// Callers often type a formula as they would in a cell. ExcelJS writes the
// equals sign into the file, where Excel has to repair it.
export function formulaText(formula: unknown): string {
  if (formula === undefined || formula === null || formula === 0) return '';
  // ExcelJS writes a number as the expression.
  if (Number.isFinite(formula)) return String(formula);
  return typeof formula === 'string' ? formula.replace(/^\s*=\s*/, '') : (formula as string);
}

export const MAX_FORMULA = 8192;
export function checkFormula(formula: string): void {
  checkText(formula);
  if (!formula.trim() || formula.trimStart().startsWith('=') || formula.length > MAX_FORMULA)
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

function sameLabel(a: unknown, b: FormulaResult): boolean {
  if (isDate(a) && isDate(b)) return a.getTime() === b.getTime();
  if (a && typeof a === 'object' && 'error' in a && isError(b)) return a.error === b.error;
  return a === b;
}

// A formula has one displayed value. Derive the label of its link from the
// cached result and never keep a second one.
function formulaLink(input: object, result: FormulaResult = null) {
  const { text, hyperlink, tooltip } = input as Partial<CellHyperlinkValue<HyperlinkLabel>>;
  if (isUnlinked(hyperlink)) return {};
  const tip = tooltip ?? undefined;
  checkHyperlink(hyperlink!, tip);
  const label = result ?? '';
  if (text !== undefined && text !== null && !Number.isNaN(text) && !sameLabel(text, label))
    throw new TypeError('The label of a linked formula must match its result');
  return { text: label, hyperlink: hyperlink!, ...(tip !== undefined && { tooltip: tip }) };
}

function isUnlinked(hyperlink: string | null | undefined): boolean {
  return hyperlink === undefined || hyperlink === null || hyperlink === '';
}

function storeValue(value: CellValue, assigned: boolean, context?: ModelValues): StoredCellValue {
  if (value === null || value === undefined) return null;
  if (typeof value !== 'object' || isDate(value)) return scalar(value, assigned, context);
  if (value instanceof JsonValue) return value;
  // ExcelJS treats a String object as a string. The tag also covers other realms.
  if (Object.prototype.toString.call(value) === '[object String]')
    return scalar(String(value), assigned, context);
  // Only a record that plainly describes a picture counts. Another one with
  // this key stays JSON.
  const { image } = value as { image?: unknown };
  if (image && typeof image === 'object' && 'imageId' in image) {
    const holds = (key: string) => (Reflect.get(value, key) ?? undefined) !== undefined;
    if (['formula', 'sharedFormula', 'sharedString', 'richText', 'hyperlink'].some(holds))
      throw new TypeError('A cell with a picture holds nothing else');
    if (!holds('error') && Object.keys(value).every((key) => key === 'image' || key === 'error'))
      return checkedError('#VALUE!', image as CellImage);
  }
  // Inherited kind keys are not a plain record. They stay an error below.
  if (kindKeys.every((key) => !(key in value))) return storeJson(value);
  const hasFormula = hasField(value, 'formula') || hasField(value, 'sharedFormula');
  const otherKinds = ['sharedString', 'richText', 'error'].filter((key) => hasField(value, key));
  // Only a link can accompany a formula.
  if (otherKinds.length + Number(hasFormula || hasField(value, 'hyperlink')) !== 1)
    throw new TypeError('Expected a single cell value');
  const input = value as Exclude<StoredCellValue, Scalar | JsonValue | null>;
  if ('sharedString' in input) {
    if (!Number.isSafeInteger(input.sharedString) || input.sharedString < 0)
      throw new RangeError('Invalid shared string index');
    return Object.freeze({ sharedString: input.sharedString });
  }
  if ('richText' in input) return storeRich(input, assigned, context);
  if ('error' in input) return storeError(input, assigned, context);
  if ('sharedFormula' in input || 'formula' in input) {
    const { date1904 } = input;
    let { result } = input;
    // ExcelJS writes NaN as the cached value, which Excel has to repair.
    if (Number.isNaN(result)) result = undefined;
    const expression = hasField(input, 'formula') ? formulaText(input.formula) : '';
    // Without an expression there is no formula. Keep the supplied result.
    if (expression === '' && !('sharedFormula' in input)) {
      const { hyperlink, tooltip, text } = input as Partial<CellHyperlinkValue<HyperlinkLabel>>;
      if (!isUnlinked(hyperlink))
        return storeValue(
          { text: text ?? result ?? hyperlink!, hyperlink: hyperlink!, tooltip } as CellValue,
          assigned,
          context,
        );
      return result === undefined ? null : storeFormulaResult(result, assigned, context);
    }
    if (date1904 !== undefined && typeof date1904 !== 'boolean')
      throw new TypeError('Invalid formula date system');
    const cached = result === undefined ? undefined : storeFormulaResult(result, assigned, context);
    const metadata = {
      ...(cached !== undefined && { result: cached }),
      ...(date1904 !== undefined && { date1904 }),
      ...formulaLink(input, cached),
    };
    if ('sharedFormula' in input) {
      if (!hasField(input, 'sharedFormula')) throw new TypeError('Invalid shared formula');
      const range = Range.parse(input.sharedFormula);
      if (range.count !== 1) throw new RangeError('Expected a shared formula master address');
      if ('shareType' in input || 'ref' in input)
        throw new TypeError('Unexpected group metadata on a shared formula link');
      const formula = expression === '' ? undefined : expression;
      if (formula !== undefined) checkFormula(formula);
      return Object.freeze({
        sharedFormula: range.tl,
        ...(formula !== undefined && { formula }),
        ...metadata,
      });
    }
    const { shareType, ref, dynamic } = input;
    const formula = expression;
    checkFormula(formula);
    if (dynamic !== undefined && typeof dynamic !== 'boolean')
      throw new TypeError('Invalid dynamic array flag');
    if (dynamic && shareType !== 'array')
      throw new TypeError('Only an array formula can be dynamic');
    // Without a share type the range only declares where followers may go.
    if (shareType === undefined)
      return Object.freeze({
        formula,
        ...(ref && { ref: Range.parseCorners(ref).range }),
        ...metadata,
      });
    if ((shareType !== 'shared' && shareType !== 'array') || !ref)
      throw new RangeError('A shared or array formula requires a range');
    // ExcelJS names a one-cell array by its cell alone.
    const range = Range.parseCorners(ref);
    const bounds = shareType === 'array' ? range.shortRange : range.range;
    return Object.freeze({
      formula,
      shareType,
      ref: bounds,
      ...(dynamic && { dynamic }),
      ...metadata,
    });
  }
  if ('hyperlink' in input && hasField(input, 'hyperlink')) {
    const { hyperlink } = input;
    const tooltip = input.tooltip ?? undefined;
    const unlinked = isUnlinked(hyperlink);
    let label: unknown = input.text;
    // A link without a label shows its target. A label without a target is plain text.
    if (label === undefined || label === null) {
      if (unlinked) return null;
      label = hyperlink;
    }
    if (!isHyperlinkLabel(label)) throw new TypeError('Unsupported hyperlink label');
    const text = storeLabel(label, assigned, context);
    if (unlinked) return text;
    checkHyperlink(hyperlink, tooltip);
    return Object.freeze(
      tooltip === undefined ? { text, hyperlink } : { text, hyperlink, tooltip },
    );
  }
  throw new TypeError('Expected a formula or hyperlink object');
}

// Replace a cached date or error together with the label of its link.
function withResult<T extends object>(stored: T, result: FormulaResult): T {
  return { ...stored, result, ...('hyperlink' in stored && { text: result }) };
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
  if (value instanceof JsonValue) return JSON.parse(value.text) as StoredCellValue;
  if (isDate(value)) return new Date(value);
  if (value && typeof value === 'object' && 'result' in value && isDate(value.result))
    return withResult(value, new Date(value.result));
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

// Excel holds no more in the tip of a link.
export function checkTooltip(tooltip: string | undefined): void {
  if ((tooltip?.length ?? 0) > 255)
    throw new RangeError('Hyperlink tooltip exceeds 255 characters');
}

/** A value that the workbook already holds keeps a tip of any length. */
export function assignCellValue(input: CellValue, held = false): StoredCellValue {
  const stored = storeValue(input, true);
  if (!held && stored && typeof stored === 'object' && 'hyperlink' in stored)
    checkTooltip(stored.tooltip);
  return stored;
}

export function liveCellValue(stored: StoredCellValue): LiveCellValue {
  if (stored instanceof JsonValue) return stored.raw as LiveCellValue;
  if (isDate(stored)) return stored;
  if (stored && typeof stored === 'object') {
    if ('result' in stored && isError(stored.result))
      return withResult(stored, liveError(stored.result)) as LiveCellValue;
    if ('hyperlink' in stored) {
      const { text } = stored;
      return {
        ...stored,
        text: isRich(text) ? liveRich(text) : isError(text) ? liveError(text) : text,
      };
    }
    if ('error' in stored) return liveError(stored);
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
  const copy = copyError(captureError(stored));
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
  if (stored instanceof JsonValue) return stored as Editable<JsonValue>;
  if ('result' in stored) {
    if (isDate(stored.result)) return withResult(stored, checkedDate(stored.result, context));
    if (isError(stored.result)) return withResult(stored, modelError(stored.result, context));
  }
  if ('hyperlink' in stored) {
    const { text } = stored;
    if (isRich(text)) return { ...stored, text: context.richText.capture(text) };
    if (isError(text)) return { ...stored, text: modelError(text, context) };
    return { ...stored, text: isDate(text) ? checkedDate(text, context) : text };
  }
  if (isRich(stored)) return context.richText.capture(stored);
  if ('error' in stored) return modelError(stored, context);
  return structuredClone(stored);
}

export function captureCellValue(stored: StoredCellValue): StoredCellValue {
  if (!stored || typeof stored !== 'object') return stored;
  if (isDate(stored)) return checkedDate(stored);
  if ('result' in stored) {
    if (isError(stored.result))
      return Object.freeze(withResult(stored, captureError(stored.result)));
    if (isDate(stored.result)) return Object.freeze(withResult(stored, checkedDate(stored.result)));
  }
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
  if (value instanceof JsonValue) return ValueType.String;
  if ('sharedString' in value) return ValueType.SharedString;
  if ('error' in value) return ValueType.Error;
  if ('richText' in value) return ValueType.RichText;
  if ('hyperlink' in value) return ValueType.Hyperlink;
  return ValueType.Formula;
}

export function displayText(value: StoredCellValue): string {
  if (value === null) return '';
  if (typeof value !== 'object' || isDate(value)) return String(value);
  if (value instanceof JsonValue) return value.text;
  if ('sharedString' in value) return String(value.sharedString);
  if ('error' in value) return value.error;
  if ('richText' in value) return value.richText.map((run) => run.text).join('');
  if ('sharedFormula' in value || 'formula' in value) return displayText(value.result ?? null);
  return displayText(value.text);
}
