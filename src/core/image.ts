import { Anchor, type IAnchor } from './anchor.js';
import { Range } from './range.js';
import type { Worksheet } from './worksheet.js';
import { checkHyperlink, checkText } from './value.js';
import { MAX_COLUMNS, MAX_ROWS } from './address.js';

export interface Image {
  readonly extension: 'jpeg' | 'gif' | 'png';
  readonly base64?: string;
  readonly buffer?: Uint8Array | ArrayBuffer;
  readonly filename?: string;
}
export interface Media {
  readonly type: 'image';
  readonly name: string;
  readonly extension: Image['extension'];
  readonly buffer: Uint8Array;
}
export interface ImageHyperlinkValue {
  readonly hyperlink: string;
  readonly tooltip?: string;
}
type Position =
  | Pick<IAnchor, 'col' | 'row'>
  | Pick<IAnchor, 'nativeCol' | 'nativeRow' | 'nativeColOff' | 'nativeRowOff'>;
interface CommonPosition {
  readonly tl: Position;
  readonly editAs?: 'oneCell' | 'twoCell' | 'absolute';
  readonly hyperlinks?: ImageHyperlinkValue;
}
export interface ImageRange extends CommonPosition {
  readonly br: Position;
}
export interface ImagePosition extends CommonPosition {
  readonly ext: { readonly width: number; readonly height: number };
}
export interface ImagePlacement {
  readonly type: 'image';
  readonly imageId: number;
  readonly range: {
    readonly tl: Anchor;
    readonly br?: Anchor;
    readonly ext?: ImagePosition['ext'];
    readonly editAs: NonNullable<CommonPosition['editAs']>;
    readonly hyperlinks?: ImageHyperlinkValue;
  };
}
export function decodeImage(source: string, extension: Image['extension']): Uint8Array {
  const prefix = 'data:image/' + extension + ';base64,';
  const data = source.startsWith(prefix) ? source.slice(prefix.length) : source;
  if (!data) throw new RangeError('Empty base64 image');
  return Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
}
// Only a validated image and its registration index determine the part name.
export function imageMedia(image: Image, index: number, fileBytes?: Uint8Array): Media {
  const { extension, buffer, base64 } = image;
  const bytes =
    (buffer instanceof ArrayBuffer ? new Uint8Array(buffer) : buffer) ??
    (base64 !== undefined ? decodeImage(base64, extension) : fileBytes);
  if (!bytes?.length) throw new RangeError('Empty image source');
  return { type: 'image', name: 'image' + (index + 1), extension, buffer: bytes };
}

export function imageSnapshot({ extension, filename, base64, buffer }: Image): Image {
  if (!['jpeg', 'png', 'gif'].includes(extension)) throw new RangeError('Unsupported image format');
  if ([buffer, filename, base64].filter((v) => v !== undefined).length !== 1)
    throw new TypeError('Expected one image source');
  if (filename !== undefined) {
    checkText(filename);
    if (!filename || filename.includes('\0')) throw new RangeError('Invalid image filename');
    return Object.freeze({ extension, filename });
  }
  if (base64 !== undefined) {
    if (!decodeImage(base64, extension).length) throw new RangeError('Empty image');
    return Object.freeze({ extension, base64 });
  }
  if (buffer instanceof ArrayBuffer) buffer = new Uint8Array(buffer);
  if (!(buffer instanceof Uint8Array) || !buffer.length)
    throw new TypeError('Expected image bytes');
  return Object.freeze({ extension, buffer: new Uint8Array(buffer) });
}

function imageLink({ hyperlink, tooltip }: ImageHyperlinkValue): ImageHyperlinkValue {
  checkHyperlink(hyperlink, tooltip);
  return Object.freeze(tooltip === undefined ? { hyperlink } : { hyperlink, tooltip });
}

export function placement(
  sheet: Worksheet,
  imageId: number,
  input: string | ImageRange | ImagePosition,
): ImagePlacement {
  if (typeof input === 'string') {
    const { top, left, bottom, right } = Range.parse(input);
    input = { tl: { col: left - 1, row: top - 1 }, br: { col: right, row: bottom } };
  }
  const { editAs = 'oneCell', hyperlinks } = input;
  if (!['oneCell', 'twoCell', 'absolute'].includes(editAs))
    throw new RangeError('Invalid image positioning mode');
  const tl = new Anchor(sheet, input.tl);
  if (tl.col >= MAX_COLUMNS || tl.row >= MAX_ROWS)
    throw new RangeError('Image starts outside sheet');
  const common = {
    tl,
    editAs,
    ...(hyperlinks !== undefined && { hyperlinks: imageLink(hyperlinks) }),
  };
  if ('br' in input) {
    const br = new Anchor(sheet, input.br);
    if (br.col <= tl.col || br.row <= tl.row || 'ext' in input)
      throw new RangeError('Invalid image rectangle');
    return Object.freeze({ type: 'image', imageId, range: Object.freeze({ ...common, br }) });
  }
  const { width, height } = input.ext;
  for (const size of [width, height])
    if (
      !Number.isFinite(size) ||
      Math.round(size * 9525) <= 0 ||
      !Number.isSafeInteger(Math.round(size * 9525))
    )
      throw new RangeError('Invalid image dimensions');
  return Object.freeze({
    type: 'image',
    imageId,
    range: Object.freeze({ ...common, ext: Object.freeze({ width, height }) }),
  });
}
