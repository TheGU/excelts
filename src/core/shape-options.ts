import { settingsReader, type DrawingColor, type Reader } from './settings.js';
import { shapeTypes, type ShapeType } from './shape-types.js';
import { checkedFont, type Font } from './style.js';
import { richValue, type RichText } from './value.js';

export type { ShapeType };
/** An `argb` or `theme` color, as in a cell font. */
export type ShapeColor = DrawingColor;
export const lineStyles = [
  'solid',
  'dot',
  'dash',
  'lgDash',
  'dashDot',
  'lgDashDot',
  'lgDashDotDot',
  'sysDash',
  'sysDot',
  'sysDashDot',
  'sysDashDotDot',
] as const;
export const horizontalAligns = ['left', 'center', 'right', 'justify'] as const;
export const verticalAligns = ['top', 'middle', 'bottom'] as const;

export interface ShapeLine {
  readonly color?: ShapeColor | undefined;
  /** In points, up to 1584. */
  readonly width?: number | undefined;
  readonly style?: (typeof lineStyles)[number] | undefined;
}
export interface ShapeAlign {
  readonly horizontal?: (typeof horizontalAligns)[number] | undefined;
  readonly vertical?: (typeof verticalAligns)[number] | undefined;
}
export interface ShapeOptions {
  /** `'rect'` by default. */
  readonly type?: ShapeType | undefined;
  /** A text box, with its white fill and thin line. */
  readonly textBox?: boolean | undefined;
  /** A line break starts a paragraph. */
  readonly text?: string | { readonly richText: readonly RichText[] } | undefined;
  /** null for none. By default, the look of the theme. */
  readonly fill?: ShapeColor | null | undefined;
  /** null for none. By default, the look of the theme. */
  readonly line?: ShapeLine | null | undefined;
  readonly align?: ShapeAlign | undefined;
  /** For all of the text. A run of rich text can override it. */
  readonly font?: Font | undefined;
  /** Alternative text for screen readers. */
  readonly altText?: string | undefined;
  /** Degrees clockwise. */
  readonly rotation?: number | undefined;
}
/** What could be read of a loaded shape. */
export interface LoadedShapeOptions extends Omit<ShapeOptions, 'type'> {
  /** `'other'` stands for a drawn outline and for names outside the format. */
  readonly type: ShapeType | 'other';
}

const { invalid, settings, checked, text, flag, number, oneOf, color } = settingsReader('shape');

const font: Reader<Font> = (value, name) => {
  if (value === null || typeof value !== 'object' || Array.isArray(value))
    throw new TypeError(invalid(name, 'expected a font'));
  return checked(name, () => checkedFont(value as Font));
};
const richText: Reader<readonly RichText[]> = (value, name) =>
  checked(name, () => {
    const runs = richValue(value as RichText[]).richText;
    for (const run of runs)
      if (!run.text.isWellFormed()) throw new TypeError('Text contains an unpaired surrogate');
    return runs;
  });
const content: Reader<NonNullable<ShapeOptions['text']>> = (value, name) => {
  if (typeof value === 'string') return text(value, name);
  const record = settings<{ richText: readonly RichText[] }>(value, name, { richText });
  if (!record.richText) throw new TypeError(invalid(name, 'expected a string or rich text'));
  return record as { richText: readonly RichText[] };
};
const width: Reader<number> = (value, name) => {
  const points = number(value, name);
  if (points < 0 || points > 1584) throw new RangeError(invalid(name, 'expected 0 to 1584'));
  return points;
};
const rotation: Reader<number> = (value, name) => {
  const rest = number(value, name) % 360;
  // Adding zero turns -0 into 0. A tiny negative angle rounds up to 360.
  return rest < 0 ? (rest + 360) % 360 : rest + 0;
};

const readers = {
  textBox: flag,
  text: content,
  fill: color,
  line: (value: unknown, name: string) =>
    settings<ShapeLine>(value, name, {
      color,
      width,
      style: (item, place) => oneOf(lineStyles, item, place),
    }),
  align: (value: unknown, name: string) =>
    settings<ShapeAlign>(value, name, {
      horizontal: (item, place) => oneOf(horizontalAligns, item, place),
      vertical: (item, place) => oneOf(verticalAligns, item, place),
    }),
  font,
  altText: text,
  rotation,
};

// For a fill and a line, null is a setting of its own: there is none.
function withNone<T extends object>(input: unknown, options: T): T {
  const given = input as Partial<Record<'fill' | 'line', unknown>>;
  return Object.freeze({
    ...options,
    ...(given.fill === null && { fill: null }),
    ...(given.line === null && { line: null }),
  });
}

const shapeType: Reader<ShapeType> = (value, name) => {
  const found = shapeTypes.find((item) => item === value);
  if (found) return found;
  const Kind = typeof value === 'string' ? RangeError : TypeError;
  throw new Kind(invalid(name, 'expected a preset shape, such as rect or ellipse'));
};

/** A checked and frozen copy of the options of a new shape. */
export function shapeOptions(input: unknown): ShapeOptions {
  const options = settings<ShapeOptions>(input, '', {
    type: shapeType,
    ...readers,
  });
  return withNone(input, options);
}

/** The same for what was read of a loaded shape. */
export function loadedShapeOptions(input: unknown): LoadedShapeOptions {
  const options = settings<LoadedShapeOptions>(input, '', {
    type: (value, name) => (value === 'other' ? value : shapeType(value, name)),
    ...readers,
  });
  if (!options.type) throw new TypeError('Missing shape setting type');
  return withNone(input, options as LoadedShapeOptions);
}
