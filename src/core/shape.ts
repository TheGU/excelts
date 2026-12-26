import { checkedPlace, LoadedObjects, plainRange, type DrawingPosition } from './drawn-object.js';
import { captureRange, checkedExtent, type ObjectRange } from './position.js';
import type { KeptShape, KeptXml } from './preserved.js';
import {
  loadedShapeOptions,
  shapeOptions,
  type LoadedShapeOptions,
  type ShapeOptions,
  type ShapeType,
} from './shape-options.js';
import type { Worksheet } from './worksheet.js';

/** Two corners, a corner and a size in pixels, or the range of another shape. */
export type ShapePosition = DrawingPosition;

interface CommonShape {
  /** Edit the corners to move the shape. */
  readonly range: ObjectRange;
}
/** A shape that `addShape` made. */
export interface AddedShape extends CommonShape {
  readonly loaded: false;
  readonly type: ShapeType;
  /** A frozen copy. To change a shape, remove it and add another one. */
  readonly options: ShapeOptions;
}
/** A shape of a loaded file. It is written again as it was. */
export interface LoadedShape extends CommonShape {
  readonly loaded: true;
  readonly type: ShapeType | 'other';
  /** Only what could be read. */
  readonly options: LoadedShapeOptions;
}
export type Shape = AddedShape | LoadedShape;

/** A new shape in a worksheet model. */
export interface ShapeModel {
  options: ShapeOptions;
  range: ShapePosition;
  /** How many pictures of the worksheet lie below it. By default, all of them. */
  index?: number | undefined;
  /** How many charts of the model lie below it. By default, all of them. */
  charts?: number | undefined;
}

const shapes = new WeakSet<object>();
export const isShape = (value: object): value is Shape => shapes.has(value);
function register<T extends Shape>(shape: T): T {
  shapes.add(shape);
  return Object.freeze(shape);
}

export function newShape(
  sheet: Worksheet,
  input: ShapeOptions,
  position: string | ShapePosition,
): AddedShape {
  const options = shapeOptions(input);
  return register({
    loaded: false,
    type: options.type ?? 'rect',
    options,
    range: plainRange(sheet, position, 'shape'),
  });
}

export function shapeModel({ options, range }: AddedShape, sheet: Worksheet): ShapeModel {
  captureRange(range, sheet, 'shape');
  const { tl, br, ext, editAs } = range;
  const start = { tl: tl.model, editAs };
  return {
    options: structuredClone(options),
    range: br ? { ...start, br: br.model } : { ...start, ext: checkedExtent(ext!, 'shape') },
  };
}
function below(value: unknown): number {
  if (value === undefined || value === null) return Infinity;
  if (!Number.isSafeInteger(value) || (value as number) < 0)
    throw new RangeError('Invalid shape index');
  return value as number;
}
/** A shape of a model and how many pictures and charts lie below it. */
export function restoreShape(
  sheet: Worksheet,
  input: ShapeModel,
): [AddedShape, pictures: number, charts: number] {
  if (!input || typeof input !== 'object') throw new TypeError('Expected a shape model');
  const { options, range, index, charts } = input;
  return [newShape(sheet, options, range), below(index), below(charts)];
}

/** A checked copy of what was read of a shape. The markup of its anchor must place it. */
export function checkedKeptShape(shape: KeptShape, xml: KeptXml): KeptShape {
  return {
    options: loadedShapeOptions(shape.options),
    ...checkedPlace(shape, xml, 'shape'),
  };
}

/** The handles of the shapes that a worksheet was loaded with. */
export const loadedShapes = (sheet: Worksheet): LoadedObjects<LoadedShape> =>
  new LoadedObjects(sheet, 'shape', ({ shape }) => {
    if (!shape) return undefined;
    const { options } = shape;
    return {
      place: shape,
      handle: (range) => register({ loaded: true, type: options.type, options, range }),
    };
  });
