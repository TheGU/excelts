import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { farCorner, sheetBoxes, sheetPoints, type NativePosition } from './anchor.js';
import type { Cell } from './cell.js';
import type { ImagePlacement } from './image.js';
import { anchorNumbers, isAnchor, type CellNote } from './note.js';
import type { ObjectRange } from './position.js';
import { shownImages, type CornerSlot, type KeptXml } from './preserved.js';
import { moveSpan, type GridSplice } from './splice.js';
import type { Worksheet } from './worksheet.js';

/** Move with both corners, only with the first one, or stay in place on the sheet. */
type Mode = 'twoCell' | 'oneCell' | 'absolute';
interface Box {
  readonly start: NativePosition;
  readonly end: NativePosition;
}
const pixel = 9525;
const origin = { nativeCol: 0, nativeColOff: 0, nativeRow: 0, nativeRowOff: 0 };

/** Moves boxes that lie over the cells. An edit changes the sizes of the rows or columns
 * under a box, so it is measured before the edit and placed after it. */
class BoxMoves {
  readonly #sheet: Worksheet;
  readonly #lines: GridSplice;
  readonly #index: 'nativeRow' | 'nativeCol';
  readonly #offset: 'nativeRowOff' | 'nativeColOff';
  readonly #max: number;
  readonly #before: ReturnType<typeof sheetPoints>;
  #after: ReturnType<typeof sheetPoints> | undefined;
  #boxes: ReturnType<typeof sheetBoxes> | undefined;

  constructor(sheet: Worksheet, lines: GridSplice) {
    const rows = lines.axis === 'row';
    this.#sheet = sheet;
    this.#lines = lines;
    this.#index = rows ? 'nativeRow' : 'nativeCol';
    this.#offset = rows ? 'nativeRowOff' : 'nativeColOff';
    this.#max = rows ? MAX_ROWS : MAX_COLUMNS;
    this.#before = sheetPoints(sheet);
  }

  /** The box after the edit, to be asked for once the edit is done. Undefined if the
   * edit is behind the box. */
  stage(box: Box, mode: Mode): (() => Box) | undefined {
    const { start: first, remove } = this.#lines;
    const [from, to] = [box.start[this.#index] + 1, this.#lastLine(box.end)];
    if (Math.max(from, to) < first) return undefined;
    const start = this.#corner(box.start, from, this.#max - 1);
    const end = this.#corner(box.end, to, this.#max);
    const moved = { start, end: this.#compare(end, start) < 0 ? start : end };
    if (mode === 'twoCell') return () => moved;
    const [near, far] = [this.#distance(box.start), this.#distance(box.end)];
    if (mode === 'absolute')
      return () => ({ start: this.#place(box.start, near), end: this.#place(box.end, far) });
    // All lines of the box move together.
    if (from >= first + remove) return () => moved;
    return () => {
      const at = this.size({ start: origin, end: start });
      return { start, end: this.#place(box.end, at + far - near) };
    };
  }

  /** The height of a box after an edit of rows, or its width after one of columns. */
  size({ start, end }: Box): number {
    this.#after ??= sheetPoints(this.#sheet);
    const key = this.#index === 'nativeRow' ? 'y' : 'x';
    return this.#after(end)[key] - this.#after(start)[key];
  }

  // A box that ends at the start of a line does not cover it.
  #lastLine(at: NativePosition): number {
    const index = at[this.#index];
    return at[this.#offset] || !index ? index + 1 : index;
  }
  #corner(at: NativePosition, line: number, last: number): NativePosition {
    const { start, remove } = this.#lines;
    const span = moveSpan(line, line, this.#lines);
    if (span) return { ...at, [this.#index]: at[this.#index] + span[0] - line };
    // The next line takes the place of a deleted one. A corner that would leave the
    // sheet stops at its end.
    return { ...at, [this.#index]: remove ? start - 1 : last, [this.#offset]: 0 };
  }
  #compare(a: NativePosition, b: NativePosition): number {
    return a[this.#index] - b[this.#index] || a[this.#offset] - b[this.#offset];
  }
  #distance(at: NativePosition): number {
    const { x, y } = this.#before(at);
    return this.#index === 'nativeRow' ? y : x;
  }
  /** Only the edited axis can change. */
  #place(at: NativePosition, distance: number): NativePosition {
    this.#boxes ??= sheetBoxes(this.#sheet);
    const rows = this.#index === 'nativeRow';
    const [, corner] = this.#boxes(origin, rows ? 0 : distance, rows ? distance : 0);
    return {
      ...at,
      [this.#index]: corner[this.#index],
      [this.#offset]: Math.round(corner[this.#offset]),
    };
  }
}

/** Stage a picture, a new chart or another object with a range. */
function moveObject(
  object: ImagePlacement | { readonly range: ObjectRange },
  sheet: Worksheet,
  boxes: BoxMoves,
  side: 'width' | 'height',
): (() => void) | undefined {
  const { tl, br, ext, editAs } = object.range;
  const start = tl.model;
  const end = br?.model ?? farCorner(sheet, start, ext!.width * pixel, ext!.height * pixel);
  const next = boxes.stage({ start, end }, editAs);
  return (
    next &&
    (() => {
      const box = next();
      tl.model = box.start;
      if (br) br.model = box.end;
      else if (editAs === 'twoCell') {
        const size = boxes.size(box) / pixel;
        if (Math.abs(size - ext![side]) <= 1e-6) return;
        // Only the record of a picture belongs to the caller, who can use it elsewhere.
        if (!('model' in object)) ext![side] = size;
        else {
          const { model } = object;
          object.model = {
            ...model,
            range: { ...model.range, tl: box.start, ext: { ...ext!, [side]: size } },
          };
        }
      }
    })
  );
}

const position = ({
  nativeCol,
  nativeColOff,
  nativeRow,
  nativeRowOff,
}: NativePosition): NativePosition => ({ nativeCol, nativeColOff, nativeRow, nativeRowOff });

/** Stage the corners in the markup of a kept drawing. Alternate content can have several
 * anchors, and one with a size has no second corner. */
function moveCorners(xml: KeptXml, boxes: BoxMoves): ((xml: KeptXml) => KeptXml) | undefined {
  const moves: ((target: KeptXml[number][]) => void)[] = [];
  const corners = xml.flatMap((slot, index): { slot: CornerSlot; index: number }[] =>
    typeof slot !== 'string' && slot.slot === 'corner' ? [{ slot, index }] : [],
  );
  for (const [i, { slot, index }] of corners.entries()) {
    const next = corners[i + 1];
    const last = next?.slot.element === 'to' ? next : undefined;
    const box = { start: position(slot), end: position(last?.slot ?? slot) };
    // A file can place an object outside the sheet.
    const inside =
      box.start.nativeCol < MAX_COLUMNS &&
      box.start.nativeRow < MAX_ROWS &&
      box.end.nativeCol <= MAX_COLUMNS &&
      box.end.nativeRow <= MAX_ROWS;
    if (slot.element === 'to' || !inside) continue;
    const moved = boxes.stage(box, last ? (slot.editAs ?? 'twoCell') : 'oneCell');
    if (!moved) continue;
    moves.push((target) => {
      const { start, end } = moved();
      target[index] = { ...slot, ...start };
      if (last) target[last.index] = { ...last.slot, ...end };
    });
  }
  if (!moves.length) return undefined;
  return (current) => {
    const target = [...current];
    for (const move of moves) move(target);
    return target;
  };
}

/** Stage the kept drawings of a sheet. A picture inside a group is also one of its images. */
function moveKeptDrawings(sheet: Worksheet, boxes: BoxMoves): () => void {
  const drawings = sheet.preserved?.drawings ?? [];
  const shown = shownImages(drawings, sheet.getImages());
  const moves = drawings.map(({ xml }, i) => shown[i] && moveCorners(xml, boxes));
  return () => {
    if (!moves.some(Boolean)) return;
    // Formulas in the markup can have moved before. The slots keep their order.
    const { preserved } = sheet;
    const next = preserved?.drawings?.map((drawing, i) => {
      const move = moves[i];
      if (!move) return drawing;
      const pictures = drawing.pictures && shown[i]?.map(({ model }) => model);
      return { ...drawing, xml: move(drawing.xml), ...(pictures && { pictures }) };
    });
    sheet.movePreserved({ ...preserved, ...(next && { drawings: next }) });
  };
}

const noteModes = { absolute: 'absolute', oneCells: 'oneCell', twoCells: 'twoCell' } as const;

type BoxedNote = Exclude<CellNote, string> & { anchor: string };
const isBoxed = (note: CellNote | undefined): note is BoxedNote =>
  typeof note === 'object' && note.anchor !== undefined;

function noteBox({ anchor }: BoxedNote): Box {
  const at = anchorNumbers(anchor);
  const corner = (i: 0 | 4): NativePosition => ({
    nativeCol: at[i]!,
    nativeColOff: at[i + 1]! * pixel,
    nativeRow: at[i + 2]!,
    nativeRowOff: at[i + 3]! * pixel,
  });
  return { start: corner(0), end: corner(4) };
}
const boxText = ({ start, end }: Box) =>
  [start, end]
    .flatMap((at) => [
      at.nativeCol,
      Math.round(at.nativeColOff / pixel),
      at.nativeRow,
      Math.round(at.nativeRowOff / pixel),
    ])
    .join(', ');

/** Stage the objects, kept drawings and explicit note boxes of a sheet. The result runs after the
 * edit. */
export function moveDrawings(
  sheet: Worksheet,
  cells: () => Iterable<Cell>,
  lines: GridSplice,
): () => void {
  const boxes = new BoxMoves(sheet, lines);
  const side = lines.axis === 'row' ? 'height' : 'width';
  const objects = sheet
    .drawnObjects()
    .flatMap((object) => moveObject(object, sheet, boxes, side) ?? []);
  const moveKept = moveKeptDrawings(sheet, boxes);
  const notes = new Map<CellNote, () => Box>();
  for (const { note } of cells()) {
    if (!isBoxed(note) || notes.has(note)) continue;
    const next = boxes.stage(noteBox(note), noteModes[note.editAs ?? 'absolute']);
    if (next) notes.set(note, next);
  }
  return () => {
    for (const move of objects) move();
    moveKept();
    if (!notes.size) return;
    for (const cell of cells()) {
      const { note } = cell;
      const next = isBoxed(note) && notes.get(note);
      if (!next) continue;
      const text = boxText(next());
      if (text === note.anchor) continue;
      // Cells can share one note, and it belongs to the caller. A box without a size
      // cannot be saved, so such a note gets its usual one.
      const { anchor: _former, ...rest } = note;
      cell.note = { ...rest, ...(isAnchor(text) && { anchor: text }) };
    }
  };
}
