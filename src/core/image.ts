import { byteView } from './bytes.js';
import type { Anchor } from './anchor.js';
import {
  captureRange,
  checkedExtent,
  objectRange,
  type AnchorMode,
  type Corner,
  type Extent,
} from './position.js';
import type { Worksheet } from './worksheet.js';
import { checkedAltText, checkHyperlink, checkText, checkTooltip } from './value.js';

export interface Image {
  extension: 'jpeg' | 'gif' | 'png';
  base64?: string;
  buffer?: Uint8Array | ArrayBuffer;
  filename?: string;
}
/** An image registration. Import assigns an index and the original part stem. */
export interface WorkbookImage extends Image {
  type: 'image';
  name?: string;
  index?: number;
}

type ImageBytes = NonNullable<Image['buffer']>;

// ExcelJS exposes generic media metadata separately from image registrations.
// The XLSX writer uses a narrower validated image part internally.
export interface Media {
  type: string;
  name: string;
  extension: string;
  buffer: ImageBytes;
}

type ByteCopies = WeakMap<ImageBytes, ImageBytes>;

type ImageInput = Omit<Image, 'extension'> & { extension: string };
type Registration = WorkbookImage | (Media & { index?: number });

// A model transfer keeps repeated byte objects linked inside its own copy.
// Each registration still has its own identity, metadata and file permission.
export function imageCapture(mode: 'model' | 'export', fileImages?: WeakSet<Registration>) {
  const copies: ByteCopies | undefined = mode === 'model' ? new WeakMap() : undefined;
  return (image: Registration, id: number): WorkbookImage => {
    const { type, name, index } = image;
    if (type !== 'image') throw new TypeError('Expected an image registration');
    const source = imageSource(image, mode, copies);
    // Only addImage can register a filesystem source.
    if (source.filename !== undefined && !fileImages?.has(image))
      throw new TypeError('Workbook models require embedded image data');
    const result: WorkbookImage = { ...source, type };
    if (name !== undefined) {
      if (
        typeof name !== 'string' ||
        !name ||
        /[\\/\p{Cc}]/u.test(name) ||
        name === '.' ||
        name === '..'
      )
        throw new TypeError('Invalid image name');
      result.name = name;
    }
    if (index !== undefined) {
      if (index !== id) throw new RangeError('Invalid image index');
      result.index = id;
    }
    return result;
  };
}

export interface ImagePart {
  readonly type: 'image';
  readonly name: string;
  readonly extension: string;
  readonly buffer: Uint8Array;
}
export interface ImageHyperlinkValue {
  hyperlink: string;
  tooltip?: string;
}
interface CommonPosition {
  readonly tl: Corner;
  readonly editAs?: AnchorMode;
  readonly hyperlinks?: ImageHyperlinkValue;
  /** Degrees clockwise. Kept from 0 up to 360. */
  readonly rotation?: number | undefined;
  /** Alternative text for screen readers. */
  readonly altText?: string | undefined;
}
export interface ImageRange extends CommonPosition {
  readonly br: Corner;
}
export interface ImagePosition extends CommonPosition {
  readonly ext: Extent;
}
export interface ImagePlacementModel {
  type: 'image';
  imageId: number;
  range: ImageRange | ImagePosition;
  hyperlinks?: ImageHyperlinkValue;
}
type PlacementInput = Omit<ImagePlacementModel, 'range'> & {
  range: string | ImageRange | ImagePosition;
};
export interface ImagePlacement {
  readonly worksheet: Worksheet;
  get model(): ImagePlacementModel;
  set model(input: PlacementInput);
  readonly type: 'image';
  readonly imageId: number;
  readonly range: {
    readonly tl: Anchor;
    readonly br?: Anchor;
    readonly ext?: Extent;
    readonly editAs: AnchorMode;
    readonly hyperlinks?: ImageHyperlinkValue;
    /** Degrees clockwise. An assigned angle is kept from 0 up to 360. */
    rotation?: number | undefined;
    altText?: string | undefined;
  };
}
type ImageLook = Pick<CommonPosition, 'rotation' | 'altText'>;

const placements = new WeakSet<ImagePlacement>();
/** @internal */
export const isPlacement = (value: ImagePlacement): boolean => placements.has(value);
// ExcelJS keeps any media type. The extension becomes part of a ZIP path and a
// content type default, so it cannot replace one of the XML defaults.
export function isImageExtension(extension: unknown): boolean {
  return (
    typeof extension === 'string' &&
    /^[a-z\d]+$/i.test(extension) &&
    !/^(rels|xml|vml)$/i.test(extension)
  );
}
const subtypes: Readonly<Record<string, string>> = {
  jpg: 'jpeg',
  jpe: 'jpeg',
  dib: 'bmp',
  tif: 'tiff',
  emf: 'x-emf',
  wmf: 'x-wmf',
  emz: 'x-emz',
  wmz: 'x-wmz',
  svg: 'svg+xml',
  ico: 'x-icon',
  wdp: 'vnd.ms-photo',
};
export function imageContentType(extension: string): string {
  const key = extension.toLowerCase();
  return 'image/' + (Object.hasOwn(subtypes, key) ? subtypes[key] : key);
}

export function decodeImage(source: string): Uint8Array {
  const data = source.startsWith('data:') ? source.slice(source.indexOf(',') + 1) : source;
  if (!data) throw new RangeError('Empty base64 image');
  return Uint8Array.from(atob(data), (c) => c.charCodeAt(0));
}
// Imported names are metadata. Only the registration index and writer mode
// determine the part stem used for export.
export function imageStem(index: number, streaming = false): string {
  return 'image' + (streaming ? index : index + 1);
}

export function imageMedia(
  image: Image,
  index: number,
  fileBytes?: Uint8Array,
  streaming = false,
): ImagePart {
  const { extension, buffer, base64 } = image;
  const bytes = byteView(buffer) ?? (base64 !== undefined ? decodeImage(base64) : fileBytes);
  if (!bytes?.length) throw new RangeError('Empty image source');
  return { type: 'image', name: imageStem(index, streaming), extension, buffer: bytes };
}

export function imageSource(
  input: ImageInput,
  mode: 'register' | 'model' | 'export',
  copies?: ByteCopies,
): Image {
  const { filename, base64, buffer } = input;
  // The public union names the common formats. Others pass through at runtime.
  const extension = input.extension as Image['extension'];
  if (!isImageExtension(extension)) throw new RangeError('Unsupported image format');
  if ([buffer, filename, base64].filter((v) => v !== undefined).length !== 1)
    throw new TypeError('Expected one image source');
  if (filename !== undefined) {
    checkText(filename);
    if (!filename || filename.includes('\0')) throw new RangeError('Invalid image filename');
    return { extension, filename };
  }
  if (base64 !== undefined) {
    if (typeof base64 !== 'string') throw new TypeError('Expected base64 image text');
    const bytes = decodeImage(base64);
    if (!bytes.length) throw new RangeError('Empty image');
    return mode === 'export' ? { extension, buffer: bytes } : { extension, base64 };
  }
  const view = byteView(buffer);
  if (!buffer || !view?.byteLength) throw new TypeError('Expected image bytes');
  if (mode === 'register') return { extension, buffer };
  let copy = copies?.get(buffer);
  if (!copy) {
    // A view may cover only part of a pooled Node buffer. Copy its visible bytes.
    copy = ArrayBuffer.isView(buffer) ? view.slice() : view.slice().buffer;
    copies?.set(buffer, copy);
  }
  return { extension, buffer: copy };
}

function imageLink({ hyperlink, tooltip }: ImageHyperlinkValue): ImageHyperlinkValue {
  checkHyperlink(hyperlink, tooltip);
  return tooltip === undefined ? { hyperlink } : { hyperlink, tooltip };
}

export function placement(
  sheet: Worksheet,
  imageId: number,
  input: string | ImageRange | ImagePosition,
  link?: ImageHyperlinkValue,
): ImagePlacement {
  let current = { imageId, range: placementRange(sheet, input, link) };
  const handle: ImagePlacement = {
    type: 'image',
    worksheet: sheet,
    get imageId() {
      return current.imageId;
    },
    get range() {
      return current.range;
    },
    get model(): ImagePlacementModel {
      return placementModel(handle);
    },
    set model(value: PlacementInput) {
      const { type, imageId, range, hyperlinks } = value;
      if (type !== 'image') throw new RangeError('Expected an image placement');
      const id = sheet.workbook.checkImage(imageId);
      // Publish the new registration and both anchors in a single step.
      current = { imageId: id, range: placementRange(sheet, range, hyperlinks) };
    },
  };
  Object.defineProperty(handle, 'model', { enumerable: false });
  placements.add(handle);
  return Object.freeze(handle);
}

function placementRange(
  sheet: Worksheet,
  input: string | ImageRange | ImagePosition,
  link?: ImageHyperlinkValue,
): ImagePlacement['range'] {
  const { tl, editAs, ...size } = objectRange(sheet, input, 'image');
  const settings: Partial<CommonPosition> = typeof input === 'string' ? {} : input;
  const hyperlinks = link ?? settings.hyperlinks ?? undefined;
  if (hyperlinks !== undefined) checkTooltip(imageLink(hyperlinks).tooltip);
  return withLook(
    { tl, editAs, ...(hyperlinks !== undefined && { hyperlinks }), ...size },
    imageLook(settings),
  );
}

function imageRotation(value: unknown): number | undefined {
  if (value === undefined || value === null) return undefined;
  if (typeof value !== 'number') throw new TypeError('Expected an image rotation in degrees');
  if (!Number.isFinite(value)) throw new RangeError('Invalid image rotation');
  const rest = value % 360;
  // Adding zero turns -0 into 0. A tiny negative angle rounds up to 360.
  return rest < 0 ? (rest + 360) % 360 : rest + 0;
}
function imageLook(input: ImageLook): ImageLook {
  const rotation = imageRotation(input.rotation),
    altText = checkedAltText(input.altText);
  return {
    ...(rotation !== undefined && { rotation }),
    ...(altText !== undefined && { altText }),
  };
}

// The range is frozen. These two settings can still change, and are checked
// at the assignment.
function withLook<T extends object>(range: T, look: ImageLook) {
  let { rotation, altText } = look;
  return Object.freeze(
    Object.defineProperties(range as T & ImagePlacement['range'], {
      rotation: {
        enumerable: true,
        get: () => rotation,
        set: (value: unknown) => {
          rotation = imageRotation(value);
        },
      },
      altText: {
        enumerable: true,
        get: () => altText,
        set: (value: unknown) => {
          altText = checkedAltText(value);
        },
      },
    }),
  );
}

const imageExtent = (size: Extent) => checkedExtent(size, 'image');

// A transfer may reuse the validated size or link of a previous placement.
// Coordinates always belong to the individual picture.
export const imageFields = Object.freeze({ extent: imageExtent, link: imageLink });

export function placementModel(
  { imageId, range, worksheet }: Pick<ImagePlacement, 'imageId' | 'range' | 'worksheet'>,
  fields = imageFields,
): ImagePlacementModel {
  const { tl, br, ext, hyperlinks, editAs, ...look } = captureImageRange(range, worksheet, fields);
  const start = { tl: tl.model, editAs, ...look };
  return {
    type: 'image',
    imageId,
    ...(hyperlinks && { hyperlinks }),
    range: br ? { ...start, br: br.model } : { ...start, ext: ext! },
  };
}

// Check and copy only the fields we will serialize. Link and dimension
// objects may be shared, have class getters or carry unrelated properties.
export function captureImageRange(
  range: ImagePlacement['range'],
  worksheet: Worksheet,
  fields = imageFields,
) {
  const { tl, br, editAs, ext, hyperlinks } = range;
  const link = hyperlinks && fields.link(hyperlinks);
  const size = ext && fields.extent(ext);
  captureRange(range, worksheet, 'image');
  return { tl, br, editAs, ext: size, hyperlinks: link, ...imageLook(range) };
}
