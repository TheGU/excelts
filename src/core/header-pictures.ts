import { copySource } from './loaded-pictures.js';
import { checkText } from './value.js';

export const headerSides = ['left', 'center', 'right'] as const;
export type HeaderSide = (typeof headerSides)[number];

export interface HeaderFooterPicture {
  imageId: number;
  /** Pixels at 96 dpi, as the `ext` of a sheet picture. */
  width: number;
  height: number;
  /** Alternative text for screen readers. */
  altText?: string;
}

export type HeaderPictureSet = Partial<Record<HeaderSide, HeaderFooterPicture>>;

const record = (value: unknown): value is object =>
  typeof value === 'object' && value !== null && !Array.isArray(value);

function checkedPicture(input: unknown): HeaderFooterPicture {
  if (!record(input)) throw new TypeError('Expected a header picture');
  const { imageId, width, height, altText } = input as Partial<HeaderFooterPicture>;
  if (typeof imageId !== 'number') throw new TypeError('Expected a header picture image ID');
  for (const size of [width, height]) {
    if (typeof size !== 'number') throw new TypeError('Expected a header picture width and height');
    if (!(size > 0 && size <= 1e6)) throw new RangeError('Invalid header picture size');
  }
  const picture: HeaderFooterPicture = { imageId, width: width!, height: height! };
  if (altText !== undefined && altText !== null) {
    if (typeof altText !== 'string') throw new TypeError('Expected header picture text');
    checkText(altText);
    if (altText) picture.altText = altText;
  }
  return copySource(input as HeaderFooterPicture, picture);
}

/** Copy the pictures of the named sections. Unset entries are left out. */
export function captureHeaderPictures<Name extends string>(
  input: unknown,
  names: readonly Name[],
): Partial<Record<Name, HeaderPictureSet>> | undefined {
  // Reject unknown keys, so that a misspelled section does not lose its picture.
  const entries = <Key extends string>(value: unknown, known: readonly Key[]) => {
    if (value === undefined || value === null) return [];
    if (!record(value)) throw new TypeError('Invalid header pictures');
    return Object.entries(value).map(([key, item]: [string, unknown]) => {
      if (!(known as readonly string[]).includes(key))
        throw new RangeError(`Unknown header picture section ${key}`);
      return [key as Key, item] as const;
    });
  };
  const result: Partial<Record<Name, HeaderPictureSet>> = {};
  for (const [name, sides] of entries(input, names)) {
    const set: HeaderPictureSet = {};
    for (const [side, picture] of entries(sides, headerSides))
      if (picture !== undefined && picture !== null) set[side] = checkedPicture(picture);
    if (Object.keys(set).length) result[name] = set;
  }
  return Object.keys(result).length ? result : undefined;
}

/** The sections of a header or footer text that show a picture. */
export function pictureSides(text: string): Set<HeaderSide> {
  const sides = new Set<HeaderSide>();
  // Text before the first section code is centered.
  let side: HeaderSide = 'center';
  for (let i = text.indexOf('&'); i >= 0; i = text.indexOf('&', i)) {
    const code = text.charAt(i + 1).toUpperCase();
    i += 2;
    if (code === 'L') side = 'left';
    else if (code === 'C') side = 'center';
    else if (code === 'R') side = 'right';
    else if (code === 'G') sides.add(side);
    else if (code === '"') {
      // A font name and style can hold any text.
      const end = text.indexOf('"', i);
      if (end < 0) break;
      i = end + 1;
    }
    // Any other code, such as the literal `&&`, has no effect here.
  }
  return sides;
}
