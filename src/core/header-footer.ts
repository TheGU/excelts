import { checkContent } from './value.js';
import { looseFlag } from './loose.js';
import { captureHeaderPictures, type HeaderPictureSet } from './header-pictures.js';
import { isForeign, type PictureBook } from './loaded-pictures.js';

export interface HeaderFooter {
  differentFirst?: boolean;
  differentOddEven?: boolean;
  firstHeader?: string | null;
  firstFooter?: string | null;
  evenHeader?: string | null;
  evenFooter?: string | null;
  oddHeader?: string | null;
  oddFooter?: string | null;
  /** Pictures for the sections whose text has `&G`. */
  pictures?: Partial<Record<(typeof headerFields)[number], HeaderPictureSet>>;
}

export const headerFlags = ['differentFirst', 'differentOddEven'] as const;
export const headerFields = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;

export function headerImageIds({ pictures }: HeaderFooter): number[] {
  return Object.values(pictures ?? {}).flatMap((set) =>
    Object.values(set).map((picture) => picture.imageId),
  );
}

/** The settings without loaded pictures of another workbook. ExcelJS copies only the texts. */
export function withoutForeignPictures(settings: HeaderFooter, book: PictureBook): HeaderFooter {
  const { pictures, ...rest } = settings;
  const foreign = Object.values(pictures ?? {}).some((set) =>
    Object.values(set ?? {}).some((picture) => isForeign(picture, book)),
  );
  if (!foreign) return settings;
  const kept = Object.entries(pictures!).flatMap(([name, set]) => {
    const own = Object.entries(set ?? {}).filter(([, picture]) => !isForeign(picture, book));
    return own.length ? [[name, Object.fromEntries(own)]] : [];
  });
  return kept.length ? { ...rest, pictures: Object.fromEntries(kept) } : rest;
}

// Read only supported fields. A shared input may still be edited by another
// worksheet after this model, document or streaming sheet is captured.
export function captureHeaderFooter(input: HeaderFooter): HeaderFooter {
  const result: HeaderFooter = {};
  for (const key of headerFlags) {
    const value = looseFlag(input[key]);
    if (value === undefined) continue;
    if (typeof value !== 'boolean') throw new TypeError(`Invalid ${key}`);
    result[key] = value;
  }
  for (const key of headerFields) {
    const value = input[key];
    // ExcelJS writes only strings here.
    if (value === undefined || typeof value === 'number' || typeof value === 'boolean') continue;
    if (value !== null) checkContent(value);
    result[key] = value;
  }
  const pictures = captureHeaderPictures(input.pictures, headerFields);
  if (pictures) result.pictures = pictures;
  return result;
}
