import { Anchor } from './anchor.js';
import {
  anchorModes,
  captureRange,
  checkedExtent,
  objectRange,
  type AnchorMode,
  type Corner,
  type Extent,
  type ObjectRange,
} from './position.js';
import type { CornerSlot, KeptDrawing, KeptXml, PreservedContent } from './preserved.js';
import type { Worksheet } from './worksheet.js';

interface CommonPosition {
  readonly tl: Corner;
  readonly editAs?: AnchorMode;
}
/** Two corners, a corner and a size in pixels, or the range of another object. */
export type DrawingPosition =
  | (CommonPosition & { readonly br: Corner })
  | (CommonPosition & { readonly ext: Extent })
  | ObjectRange;

const positionKeys = ['tl', 'br', 'ext', 'editAs'];

/** The range of a new object that has neither a rotation nor a link. */
export function plainRange(
  sheet: Worksheet,
  input: string | DrawingPosition,
  what: string,
): ObjectRange {
  if (typeof input !== 'string') {
    if (!input || typeof input !== 'object')
      throw new TypeError(`Expected the position of the ${what}`);
    // The range of a picture has further fields, which can be unset.
    const settings: { readonly [key: string]: unknown } = { ...input };
    for (const key in settings)
      if (!positionKeys.includes(key) && settings[key] != null)
        throw new TypeError(`The position of a ${what} cannot have the setting ${key}`);
  }
  const range = objectRange(sheet, input, what);
  return Object.freeze(range.ext ? { ...range, ext: checkedExtent(range.ext, what) } : range);
}

/** What an anchor says about its place, beside the corners in its markup. */
export type KeptPlace = Pick<ObjectRange, 'editAs' | 'ext'>;

const isCorner = (item: KeptXml[number]): item is CornerSlot =>
  typeof item !== 'string' && item.slot === 'corner';

/** The range of a loaded object, from the corners in the markup around it. */
function loadedRange({ editAs, ext }: KeptPlace, xml: KeptXml, sheet?: Worksheet): ObjectRange {
  const corner = (name: CornerSlot['element']) => {
    const slot = xml.find((item): item is CornerSlot => isCorner(item) && item.element === name);
    return slot && (sheet ? new Anchor(sheet, slot) : new Anchor(slot));
  };
  const tl = corner('from');
  const br = corner('to');
  if (tl && br) return Object.freeze({ tl, editAs, br });
  if (tl && ext) return Object.freeze({ tl, editAs, ext });
  throw new RangeError('Expected the position of a drawing object');
}

/** A checked copy of the place of a loaded object. The markup of its anchor must give the rest. */
export function checkedPlace({ editAs, ext }: KeptPlace, xml: KeptXml, what: string): KeptPlace {
  if (!anchorModes.includes(editAs)) throw new RangeError(`Invalid ${what} positioning mode`);
  const place = { editAs, ...(ext && { ext: Object.freeze(checkedExtent(ext, what)) }) };
  loadedRange(place, xml);
  return place;
}

/** The handles of the objects of one kind that a worksheet was loaded with. */
export class LoadedObjects<T extends { readonly range: ObjectRange }> {
  readonly #handles = new WeakMap<KeptDrawing, T>();

  constructor(
    private readonly sheet: Worksheet,
    private readonly what: string,
    /** Undefined for a drawing that holds another kind of object. */
    private readonly read: (
      drawing: KeptDrawing,
    ) => { place: KeptPlace; handle: (range: ObjectRange) => T } | undefined,
    /** Takes over what an edit changed beside the place. */
    private readonly update?: (handle: T, drawing: KeptDrawing) => void,
  ) {}

  list(content: PreservedContent | undefined): T[] {
    return (content?.drawings ?? []).flatMap((drawing) => {
      let handle = this.#handles.get(drawing);
      if (!handle) {
        const found = this.read(drawing);
        if (!found) return [];
        handle = found.handle(loadedRange(found.place, drawing.xml, this.sheet));
        this.#handles.set(drawing, handle);
      }
      return [handle];
    });
  }
  /** The content with each object where its handle says. */
  placed(content: PreservedContent | undefined): PreservedContent | undefined {
    if (!content?.drawings) return content;
    let moved = false;
    const drawings = content.drawings.map((drawing) => {
      const handle = this.#handles.get(drawing);
      const next = handle && this.#moved(drawing, handle.range);
      if (!next) return drawing;
      moved = true;
      this.#handles.delete(drawing);
      this.#handles.set(next, handle);
      return next;
    });
    return moved ? { ...content, drawings } : content;
  }
  #moved(drawing: KeptDrawing, range: ObjectRange): KeptDrawing | undefined {
    let moved = false;
    const xml = drawing.xml.map((item) => {
      if (!isCorner(item)) return item;
      const { nativeCol, nativeColOff, nativeRow, nativeRowOff } =
        item.element === 'from' ? range.tl : (range.br ?? range.tl);
      const next = { ...item, nativeCol, nativeColOff, nativeRow, nativeRowOff };
      const same = (Object.keys(next) as (keyof CornerSlot)[]).every(
        (key) => next[key] === item[key],
      );
      moved ||= !same;
      return same ? item : next;
    });
    if (!moved) return undefined;
    captureRange(range, this.sheet, this.what);
    return { ...drawing, xml };
  }
  /** Keep the handles after an edit of the sheet replaced the drawings one by one. */
  follow(before: PreservedContent | undefined, after: PreservedContent): void {
    for (const [i, drawing] of (before?.drawings ?? []).entries()) {
      const handle = this.#handles.get(drawing);
      const next = after.drawings?.[i];
      if (!handle || !next || next === drawing) continue;
      this.#handles.delete(drawing);
      this.#handles.set(next, handle);
      this.update?.(handle, next);
      const { tl, br } = handle.range;
      for (const corner of next.xml.filter(isCorner)) {
        const anchor = corner.element === 'from' ? tl : br;
        if (anchor) anchor.model = corner;
      }
    }
  }
  /** The content without this object. The same content if the object is not in it. */
  without(content: PreservedContent | undefined, handle: T): PreservedContent | undefined {
    const drawings = content?.drawings?.filter((item) => this.#handles.get(item) !== handle);
    if (!content || !drawings || drawings.length === content.drawings?.length) return content;
    const { drawings: _, ...rest } = content;
    if (drawings.length) return { ...rest, drawings };
    return Object.keys(rest).length ? rest : undefined;
  }
}
