import { hasField, looseFlag, looseNumber } from './loose.js';

export interface Color {
  readonly argb?: string;
  readonly theme?: number;
  readonly indexed?: number;
  readonly tint?: number;
  readonly auto?: boolean;
}
export interface Font {
  readonly name?: string;
  readonly size?: number;
  readonly family?: number;
  readonly scheme?: 'minor' | 'major' | 'none';
  readonly charset?: number;
  readonly bold?: boolean;
  readonly italic?: boolean;
  readonly underline?:
    boolean | 'none' | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  readonly vertAlign?: 'superscript' | 'subscript';
  readonly strike?: boolean;
  readonly outline?: boolean;
  readonly shadow?: boolean;
  /** Squeeze the characters together. A Macintosh setting that Excel ignores elsewhere. */
  readonly condense?: boolean;
  /** Spread the characters out. A Macintosh setting that Excel ignores elsewhere. */
  readonly extend?: boolean;
  readonly color?: Color;
}
const patterns = [
  'none',
  'solid',
  'darkVertical',
  'darkHorizontal',
  'darkGrid',
  'darkTrellis',
  'darkDown',
  'darkUp',
  'lightVertical',
  'lightHorizontal',
  'lightGrid',
  'lightTrellis',
  'lightDown',
  'lightUp',
  'darkGray',
  'mediumGray',
  'lightGray',
  'gray125',
  'gray0625',
] as const;
export type FillPatterns = (typeof patterns)[number];
export interface FillPattern {
  readonly type: 'pattern';
  readonly pattern: FillPatterns;
  readonly fgColor?: Color;
  readonly bgColor?: Color;
}
export interface GradientStop {
  readonly position: number;
  readonly color: Color;
}
export interface FillGradientAngle {
  readonly type: 'gradient';
  readonly gradient: 'angle';
  readonly degree: number;
  readonly stops: readonly GradientStop[];
}
export interface FillGradientPath {
  readonly type: 'gradient';
  readonly gradient: 'path';
  /** Relative path edges. The opposite edges default to left and top on assignment. */
  readonly center: {
    readonly left: number;
    readonly top: number;
    readonly right?: number;
    readonly bottom?: number;
  };
  readonly stops: readonly GradientStop[];
}
export type Fill = FillPattern | FillGradientAngle | FillGradientPath;

const lines = [
  'thin',
  'dotted',
  'hair',
  'medium',
  'double',
  'thick',
  'dashed',
  'dashDot',
  'dashDotDot',
  'slantDashDot',
  'mediumDashed',
  'mediumDashDotDot',
  'mediumDashDot',
] as const;
export type BorderStyle = (typeof lines)[number];
export interface Border {
  readonly style?: BorderStyle;
  readonly color?: Color;
}
export interface BorderDiagonal extends Border {
  readonly up?: boolean;
  readonly down?: boolean;
}
export interface Borders {
  readonly left?: Border;
  readonly right?: Border;
  readonly top?: Border;
  readonly bottom?: Border;
  readonly diagonal?: BorderDiagonal;
}
export interface Protection {
  readonly locked?: boolean;
  readonly hidden?: boolean;
}
export interface Alignment {
  readonly horizontal?:
    'left' | 'center' | 'right' | 'fill' | 'justify' | 'centerContinuous' | 'distributed';
  readonly vertical?: 'top' | 'middle' | 'bottom' | 'distributed' | 'justify';
  readonly wrapText?: boolean;
  readonly shrinkToFit?: boolean;
  readonly indent?: number;
  readonly readingOrder?: 'rtl' | 'ltr';
  readonly textRotation?: number | 'vertical';
}
export interface Style {
  readonly numFmt?: string | undefined;
  readonly font?: Font | undefined;
  readonly fill?: Fill | undefined;
  readonly alignment?: Alignment | undefined;
  readonly border?: Borders | undefined;
  readonly protection?: Protection | undefined;
}
export type CellStyle = Style;
/** A conditional rule style. A loaded number format is a record, as in ExcelJS. */
export interface ConditionalStyle extends Omit<Style, 'numFmt'> {
  readonly numFmt?: string | { readonly id: number; readonly formatCode: string } | undefined;
}
export const defaultStyle: CellStyle = Object.freeze({});

/** @internal A cell, row or column keeps the format code of a loaded rule style. */
export function ownerStyle(style: ConditionalStyle): CellStyle {
  const format = style?.numFmt;
  return format && typeof format === 'object' && 'formatCode' in format
    ? { ...style, numFmt: format.formatCode }
    : (style as CellStyle);
}

function option(value: unknown, choices: readonly unknown[]): void {
  if (value !== undefined && !choices.includes(value)) throw new RangeError('Invalid style option');
}
function numeric(input: number, min: number, max: number, integer = false): number {
  const value = looseNumber(input)!;
  if (
    !Number.isFinite(value) ||
    value < min ||
    value > max ||
    (integer && !Number.isInteger(value))
  )
    throw new RangeError('Invalid style number');
  return value;
}
// Copy a caller's record without its null fields, which mean unset.
type Mutable<T> = { -readonly [K in keyof T]: T[K] };
// A spread keeps own fields only. Add the ones a class or prototype supplies.
function fields<T extends object>(input: T, known: readonly string[]): Mutable<T> {
  const copy: Mutable<T> = { ...input };
  for (const key of known)
    if (!Object.hasOwn(copy, key) && hasField(input, key))
      Reflect.set(copy, key, Reflect.get(input, key));
  return copy;
}
function supplied<T extends object>(input: T, known: readonly string[]): Mutable<T> {
  const copy = fields(input, known);
  for (const key of Object.keys(copy) as (keyof T)[]) if (copy[key] === null) delete copy[key];
  return copy;
}
const fontKeys = [
  'name',
  'size',
  'family',
  'scheme',
  'charset',
  'color',
  'bold',
  'italic',
  'underline',
  'vertAlign',
  'strike',
  'outline',
  'shadow',
  'condense',
  'extend',
];
const fillKeys = ['type', 'pattern', 'fgColor', 'bgColor', 'gradient', 'degree', 'center', 'stops'];
const lineKeys = ['style', 'color', 'up', 'down'];
const alignmentKeys = [
  'horizontal',
  'vertical',
  'wrapText',
  'shrinkToFit',
  'readingOrder',
  'indent',
  'textRotation',
];
function set<T extends object>(record: T, key: keyof T, value: unknown): void {
  if (value === undefined) delete record[key];
  else Reflect.set(record, key, value);
}
// ExcelJS writes any truthy flag. The words mean what they say.
function styleFlag(value: unknown): boolean | undefined {
  if (value === 'true' || value === 'false') return value === 'true';
  return looseFlag(value);
}
// Convert 0 and 1 in place. Any other value but a boolean is an error.
function flags<T extends object>(record: T, ...keys: (keyof T)[]): void {
  for (const key of keys) {
    if (record[key] === undefined) continue;
    const value = styleFlag(record[key]);
    if (value !== undefined && typeof value !== 'boolean')
      throw new TypeError('Invalid style flag');
    set(record, key, value);
  }
}
function checkString(value: string, limit: number): void {
  if (typeof value !== 'string' || !value.isWellFormed() || !value || value.length > limit)
    throw new RangeError(`Expected a style string of 1 to ${limit} characters`);
}

const automatic: Color = Object.freeze({});

export function copyColor(input: Color): Color {
  // ExcelJS writes an automatic color for text in place of a color record.
  if (typeof input === 'string') return automatic;
  // ExcelJS treats an empty RGB value as unset.
  let argb = input.argb || undefined;
  let theme = looseNumber(input.theme),
    indexed = looseNumber(input.indexed),
    tint = looseNumber(input.tint);
  // Files store this flag as text, so callers pass '1' too.
  const settings = { auto: looseNumber(input.auto) as boolean | undefined };
  flags(settings, 'auto');
  const { auto } = settings;
  // ExcelJS accepts a partial RGB/theme pair. Keep both fields so a later
  // deletion of the RGB value can reveal the theme again.
  const direct = argb !== undefined || theme !== undefined;
  const sources = Number(direct) + Number(indexed !== undefined) + Number(auto !== undefined);
  // ExcelJS writes an automatic color for a tint or an empty RGB value alone. A
  // record holding only other keys, such as rgb, stays an error.
  if (
    sources === 0 &&
    (tint !== undefined ||
      input.argb === '' ||
      (Object.prototype.toString.call(input) === '[object Object]' &&
        Object.values(input).every((value) => value === null || value === undefined)))
  )
    return automatic;
  if (sources !== 1) throw new RangeError('Expected one color source');
  if (argb !== undefined) {
    if (typeof argb !== 'string' || !/^(?:[\da-f]{6}|[\da-f]{8})$/i.test(argb))
      throw new RangeError('Expected six hexadecimal RGB or eight hexadecimal ARGB digits');
    if (argb.length === 6) argb = 'FF' + argb;
  }
  if (theme !== undefined) theme = numeric(theme, 0, 11, true);
  // Excel writes indexes past the palette, such as 81 for note text.
  if (indexed !== undefined) indexed = numeric(indexed, 0, 255, true);
  if (tint !== undefined) tint = numeric(tint, -1, 1);
  return Object.freeze({
    ...(argb !== undefined && { argb: argb.toUpperCase() }),
    ...(theme !== undefined && { theme }),
    ...(indexed !== undefined && { indexed }),
    ...(auto !== undefined && { auto }),
    ...(tint !== undefined && { tint }),
  });
}

// Keep the conventional two-coordinate shape for symmetric gradients. This
// also gives equivalent paths one style key regardless of how they were built.
export function pathCenter(input: FillGradientPath['center']): FillGradientPath['center'] {
  // ExcelJS writes no attribute for an unset edge, which means 0.
  const { left = 0, top = 0 } = input;
  const { right = left, bottom = top } = input;
  return Object.freeze({
    left: numeric(left, 0, 1),
    top: numeric(top, 0, 1),
    ...(right !== left && { right: numeric(right, 0, 1) }),
    ...(bottom !== top && { bottom: numeric(bottom, 0, 1) }),
  });
}

// A model operation may encounter the same live record through several
// components. Validate its getters once and reuse the checked identity.
class GradientCopies {
  readonly arrays = new WeakMap<readonly GradientStop[], readonly GradientStop[]>();
  readonly stops = new WeakMap<GradientStop, GradientStop>();
  readonly centers = new WeakMap<FillGradientPath['center'], FillGradientPath['center']>();
}

export class StyleCopies {
  #gradients?: GradientCopies;
  get gradients() {
    return (this.#gradients ??= new GradientCopies());
  }
  readonly fonts = new WeakMap<Font, Font>();
  readonly colors = new WeakMap<Color, Color>();
  readonly edges = new WeakMap<BorderDiagonal, BorderDiagonal>();
}

export function checkedColor(source: Color, copies?: StyleCopies): Color {
  const previous = copies?.colors.get(source);
  if (previous) return previous;
  const color = copyColor(source);
  if (color !== automatic) copies?.colors.set(source, color);
  return color;
}

// A single imported gradient may be referenced by many formats and cells.
const savedFills = new WeakSet<Fill>();
function copyFill(fill: Fill, copies?: StyleCopies): Fill | undefined {
  if (savedFills.has(fill)) return fill;
  const copy = fields(fill, fillKeys);
  // ExcelJS writes an empty fill for a missing or unknown type.
  if (copy.type !== 'pattern' && copy.type !== 'gradient') return undefined;
  const result = validatedFill(copy, copies);
  savedFills.add(result);
  return result;
}
function checkedStops(
  input: readonly GradientStop[],
  copies?: StyleCopies,
): readonly GradientStop[] {
  const gradients = copies?.gradients;
  const previous = gradients?.arrays.get(input);
  if (previous) return previous;
  if (!Array.isArray(input) || input.length < 2) throw new RangeError('Invalid gradient fill');
  const stops = Object.freeze(
    Array.from(input, (source: GradientStop) => {
      const existing = gradients?.stops.get(source);
      if (existing) return existing;
      const stop = Object.freeze({
        position: numeric(source.position, 0, 1),
        color: checkedColor(source.color, copies),
      });
      gradients?.stops.set(source, stop);
      return stop;
    }),
  );
  gradients?.arrays.set(input, stops);
  return stops;
}

function validatedFill(fill: Fill, copies?: StyleCopies): Fill {
  if (fill.type === 'pattern') {
    // ExcelJS leaves out a missing pattern, which is valid. It cannot write null.
    if (fill.pattern !== undefined && !patterns.includes(fill.pattern))
      throw new RangeError('Invalid fill pattern');
    return Object.freeze({
      type: fill.type,
      ...(fill.pattern !== undefined && { pattern: fill.pattern }),
      ...(fill.fgColor && { fgColor: checkedColor(fill.fgColor, copies) }),
      ...(fill.bgColor && { bgColor: checkedColor(fill.bgColor, copies) }),
    } as Fill);
  }
  if (fill.type !== 'gradient') throw new RangeError('Invalid gradient fill');
  const stops = checkedStops(fill.stops, copies);
  // ExcelJS writes a fill without a direction or an angle, which means a
  // linear gradient at 0 degrees.
  if (fill.gradient === 'angle' || (fill.gradient as unknown) === undefined)
    return Object.freeze({
      type: fill.type,
      gradient: 'angle',
      degree: numeric((fill as FillGradientAngle).degree ?? 0, 0, 360),
      stops,
    });
  if (fill.gradient !== 'path') throw new RangeError('Invalid gradient type');
  const centers = copies?.gradients.centers;
  let center = centers?.get(fill.center);
  if (!center) {
    center = pathCenter(fill.center);
    centers?.set(fill.center, center);
  }
  return Object.freeze({ type: fill.type, gradient: fill.gradient, center, stops });
}

function isFlag(value: unknown): boolean {
  return value === undefined || typeof value === 'boolean';
}

/** @internal ExcelJS gives `color` to every line without its own. Its types omit it. */
export interface ColoredBorders extends Borders {
  readonly color?: Color;
}
export const borderSides = ['left', 'right', 'top', 'bottom', 'diagonal'] as const;
function copyBorders(border: Borders, copies?: StyleCopies): Borders {
  const result: Partial<Record<keyof Borders, BorderDiagonal>> = {};
  for (const side of borderSides) {
    const source = border[side];
    if (!source) continue;
    let checked = copies?.edges.get(source);
    if (!checked) {
      const line: BorderDiagonal = supplied(source, lineKeys);
      // 'none' is the schema's default for an edge without a line.
      const style: unknown = line.style;
      if (style === 'none' || style === '') set(line, 'style', undefined);
      option(line.style, lines);
      for (const key of ['up', 'down'] as const)
        if (line[key] !== undefined) set(line, key, styleFlag(line[key]));
      checked = Object.freeze({
        ...line,
        ...(line.color && { color: checkedColor(line.color, copies) }),
      });
      copies?.edges.set(source, checked);
    }
    // An edge first seen on a straight side may later serve as a diagonal.
    if (side === 'diagonal' && [checked.up, checked.down].some((v) => !isFlag(v)))
      throw new TypeError('Invalid style flag');
    result[side] = checked;
  }
  const { color } = border as ColoredBorders;
  if (color && Object.values(result).some((line) => line.style && !line.color))
    return Object.freeze({ ...result, color: checkedColor(color, copies) });
  return Object.freeze(result);
}
// These currency, accounting, regional date and Thai formats have no
// single spelling. Retain the ID and let the spreadsheet choose the locale.
export function isLocaleFormat(id: number): boolean {
  return (
    Number.isInteger(id) &&
    ((id >= 5 && id <= 8) ||
      (id >= 27 && id <= 36) ||
      (id >= 41 && id <= 44) ||
      (id >= 50 && id <= 62) ||
      (id >= 67 && id <= 70) ||
      id === 81)
  );
}

/** What a loaded format holds beside the fields of ExcelJS. */
export interface FormatDetails {
  /** A built-in number format with no fixed spelling. */
  readonly numFmtId?: number | undefined;
  /** Text that looks like a number or formula was entered with an apostrophe. */
  readonly quotePrefix?: boolean | undefined;
  /** The name of a cell style. A workbook without that style uses Normal. */
  readonly cellStyle?: string | undefined;
}
const noDetails: FormatDetails = Object.freeze({});
// Keep the details off public style objects and tied to a validated snapshot.
const snapshots = new WeakMap<CellStyle, FormatDetails>([[defaultStyle, noDetails]]);
export function formatDetails(style: CellStyle): FormatDetails {
  return snapshots.get(style) ?? noDetails;
}
export function hasDetails(style: CellStyle): boolean {
  return !sameDetails(formatDetails(style), noDetails);
}
export function sameDetails(a: FormatDetails, b: FormatDetails): boolean {
  return (
    a.numFmtId === b.numFmtId && a.quotePrefix === b.quotePrefix && a.cellStyle === b.cellStyle
  );
}
export function checkedStyleName(name: string): string {
  checkString(name, 255);
  return name;
}

export function hasStyle(style: CellStyle): boolean {
  const { numFmt, font, fill, alignment, border, protection } = style;
  return Boolean(numFmt || font || fill || alignment || border || protection || hasDetails(style));
}

const underlines: readonly unknown[] = [
  true,
  false,
  'none',
  'single',
  'double',
  'singleAccounting',
  'doubleAccounting',
];

export function checkedFont(source: Font, copies?: StyleCopies): Font {
  const previous = copies?.fonts.get(source);
  if (previous) return previous;
  // Validate and freeze the same values even when a live font has getters.
  let font = supplied(source, fontKeys);
  // ExcelJS writes no element for an empty name, scheme or alignment.
  for (const key of ['name', 'scheme', 'vertAlign'] as const)
    if ((font[key] as unknown) === '') delete font[key];
  if ((font.vertAlign as unknown) === 'baseline') delete font.vertAlign;
  if (font.name !== undefined) checkString(font.name, 31);
  // ExcelJS writes no size for zero.
  if (font.size !== undefined && looseNumber(font.size) === 0) delete font.size;
  if (font.size !== undefined) set(font, 'size', numeric(font.size, 1, 409));
  if (font.charset !== undefined) set(font, 'charset', numeric(font.charset, 0, 255, true));
  if (font.family !== undefined) set(font, 'family', numeric(font.family, 0, 14, true));
  option(font.scheme, ['minor', 'major', 'none']);
  option(font.vertAlign, ['superscript', 'subscript']);
  // ExcelJS writes no underline for an unknown token.
  if (font.underline !== undefined && !underlines.includes(font.underline)) delete font.underline;
  flags(font, 'strike', 'bold', 'italic', 'outline', 'shadow', 'condense', 'extend');
  if (font.color) font = { ...font, color: checkedColor(font.color, copies) };
  const checked = Object.freeze(font);
  copies?.fonts.set(source, checked);
  return checked;
}

/** @internal The default font of a new workbook. */
export const newWorkbookFont: Font = Object.freeze({ name: 'Calibri', size: 11 });
/** @internal Applications measure this font, so it always has a name and a size. */
export function checkedDefaultFont(font: Font): Font {
  if (typeof font !== 'object') throw new TypeError('Expected a default font');
  return Object.freeze({ ...newWorkbookFont, ...checkedFont(font) });
}

const horizontals: readonly unknown[] = [
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
];
const verticals: readonly unknown[] = ['top', 'middle', 'bottom', 'distributed', 'justify'];
const directions: readonly unknown[] = ['ltr', 'rtl'];
const isText = (value: unknown) =>
  typeof value === 'string' && typeof looseNumber(value) !== 'number';

// ExcelJS silently leaves unknown tokens out of the file. It also keeps a
// negative indent or a rotation beyond 90 degrees on the cell only.
function copyAlignment(input: Alignment): Alignment | undefined {
  const result = supplied(input, alignmentKeys);
  if (!horizontals.includes(result.horizontal)) delete result.horizontal;
  if (!verticals.includes(result.vertical)) delete result.vertical;
  if (!directions.includes(result.readingOrder)) delete result.readingOrder;
  flags(result, 'shrinkToFit', 'wrapText');
  if (isText(result.indent)) delete result.indent;
  if (result.indent !== undefined) {
    const indent = Math.trunc(looseNumber(result.indent)!);
    set(result, 'indent', numeric(indent, -Number.MAX_VALUE, 250, true));
  }
  const rotation: unknown = result.textRotation;
  if (rotation !== 'vertical') {
    if (isText(rotation)) delete result.textRotation;
    else if (rotation !== undefined) {
      const degrees = Math.trunc(looseNumber(rotation)!);
      set(result, 'textRotation', numeric(degrees, -Number.MAX_VALUE, Number.MAX_VALUE));
    }
  }
  // Keep an explicit empty record, but not one that only had dropped tokens.
  if (!Object.keys(result).length && Object.keys(input).length) return undefined;
  return Object.freeze(result);
}

/** @internal The fields as validated copies. */
export function checkedStyle(input: ConditionalStyle, copies?: StyleCopies): CellStyle {
  const { numFmt: format } = input;
  let { font, fill, border, protection, alignment } = input;
  // ExcelJS reloads a conditional number format as { id, formatCode }.
  let numFmt = (
    format && typeof format === 'object' && 'formatCode' in format ? format.formatCode : format
  ) as string | undefined;
  // ExcelJS writes a number as the format code and nothing for zero or false.
  if (numFmt === null || (numFmt as unknown) === 0 || (numFmt as unknown) === false)
    numFmt = undefined;
  else if (Number.isFinite(numFmt)) numFmt = String(numFmt);
  // The empty string explicitly clears a previous format on the live style.
  if (numFmt !== undefined && numFmt !== '') checkString(numFmt, 255);
  font = font ? checkedFont(font, copies) : undefined;
  fill = fill ? copyFill(fill, copies) : undefined;
  border = border ? copyBorders(border, copies) : undefined;
  if (protection) {
    const locks = supplied(protection, ['locked', 'hidden']);
    flags(locks, 'locked', 'hidden');
    protection = Object.freeze(locks);
  } else protection = undefined;
  alignment = alignment ? copyAlignment(alignment) : undefined;
  return { numFmt, font, fill, alignment, border, protection };
}

/** @internal */
export function isSnapshot(style: CellStyle): boolean {
  return snapshots.has(style);
}

// Any number format, including an explicit clear, supersedes the ID.
function withoutFormatId(details: FormatDetails): FormatDetails {
  return details.numFmtId === undefined ? details : { ...details, numFmtId: undefined };
}

export function copyStyle(
  input: ConditionalStyle,
  details = noDetails,
  copies?: StyleCopies,
): CellStyle {
  if (isSnapshot(input as CellStyle)) return input as CellStyle;
  const snapshot = Object.freeze(checkedStyle(input, copies));
  snapshots.set(snapshot, snapshot.numFmt === undefined ? details : withoutFormatId(details));
  return snapshot;
}

/** @internal Validate just the replacement, keeping untouched frozen fields shared. */
export function withStyleField<K extends keyof CellStyle>(
  source: CellStyle,
  key: K,
  value: CellStyle[K],
): CellStyle {
  const field = copyStyle({ [key]: value })[key];
  const result = Object.freeze({ ...source, [key]: field });
  const details = formatDetails(source);
  snapshots.set(result, key === 'numFmt' ? withoutFormatId(details) : details);
  return result;
}

export const styleKeys = ['font', 'numFmt', 'alignment', 'fill', 'border', 'protection'] as const;

/** @internal Capture only the supplied style fields, including explicit clears.
 * A table column can apply one validated patch to thousands of cells. */
export class StylePatch {
  readonly keys: readonly (keyof CellStyle)[];
  readonly live: CellStyle;
  readonly snapshot: CellStyle;
  constructor(input: CellStyle, copies?: StyleCopies) {
    this.keys = styleKeys.filter((key) => Object.prototype.propertyIsEnumerable.call(input, key));
    this.live = Object.freeze(Object.fromEntries(this.keys.map((key) => [key, input[key]])));
    const checked = copyStyle(this.live, undefined, copies);
    this.snapshot = Object.freeze(Object.fromEntries(this.keys.map((key) => [key, checked[key]])));
  }

  apply(source: CellStyle): CellStyle {
    const result = Object.freeze({ ...source, ...this.snapshot });
    const details = formatDetails(source);
    snapshots.set(result, this.keys.includes('numFmt') ? withoutFormatId(details) : details);
    return result;
  }

  // Nested edits already reached every sharing cell. A replacement, even a
  // visually identical one, needs to install the new reference on each cell.
  matches(previous: StylePatch | undefined): boolean {
    return (
      !!previous &&
      this.keys.length === previous.keys.length &&
      this.keys.every((key, i) => previous.keys[i] === key && this.live[key] === previous.live[key])
    );
  }
}
