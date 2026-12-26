import type { IAnchor } from './anchor.js';
import type { LoadedChartOptions } from './chart-options.js';
import type { LoadedShapeOptions } from './shape-options.js';
import type { ImagePlacement, ImagePlacementModel } from './image.js';
import type { PivotSource, PivotValue } from './pivot-table.js';
import type { ObjectRange } from './position.js';
import { Range } from './range.js';
import type { CellStyle } from './style.js';

/** The corner of a drawing anchor, in place of its `from` or `to` element. */
export type CornerSlot = Pick<
  IAnchor,
  'nativeCol' | 'nativeColOff' | 'nativeRow' | 'nativeRowOff'
> & {
  readonly slot: 'corner';
  readonly element: 'from' | 'to';
  /** The namespace prefix of the element. Empty for the default namespace. */
  readonly prefix: string;
  /** How the object moves with the cells, on the first corner. Without it, a second corner
   * moves as well. */
  readonly editAs?: 'oneCell' | 'absolute';
};

/** An attribute that refers to something the writer numbers again. */
export type AttributeSlot = { readonly attribute: string } & (
  | { readonly slot: 'relationship'; readonly id: string }
  | { readonly slot: 'differential'; readonly style: CellStyle }
  | { readonly slot: 'numberFormat'; readonly code: string }
  | { readonly slot: 'cache'; readonly id: number }
);

/** Cells that the markup names, as text of an element or in an attribute. */
export type CellsSlot = { readonly slot: 'cells'; readonly text: string } & (
  | { readonly role: 'formula'; readonly attribute?: string }
  /** The range on a sheet that a pivot table reads. */
  | { readonly role: 'source'; readonly attribute: string; readonly sheet: string }
  /** The range that a pivot table covers on its own sheet. */
  | {
      readonly role: 'place';
      readonly attribute: string;
      /** How many rows above it belong to its filters. */
      readonly above?: number;
    }
);
export type KeptSlot = CornerSlot | AttributeSlot | CellsSlot;

/** Markup of a loaded file, with a slot at each place that depends on the rest of the saved one. */
export type KeptXml = readonly (string | KeptSlot)[];

const chartKinds = [
  'chartUserShapes',
  'image',
  'hyperlink',
  'themeOverride',
  'package',
  'chartStyle',
  'chartColorStyle',
] as const;

/** What each kind of kept part may refer to. All other content of a file is left out, and so is
 * whatever needs it: Excel repairs a workbook with a reference that leads nowhere. */
export const keptKinds = {
  chart: chartKinds,
  chartEx: chartKinds,
  chartUserShapes: ['image', 'chart', 'hyperlink'],
  chartStyle: [],
  chartColorStyle: [],
  themeOverride: [],
  package: [],
  diagramData: ['image', 'hyperlink'],
  diagramLayout: [],
  diagramQuickStyle: [],
  diagramColors: [],
  diagramDrawing: ['image', 'hyperlink'],
  image: [],
  pivotTable: ['pivotCacheDefinition'],
  pivotCacheDefinition: ['pivotCacheRecords'],
  pivotCacheRecords: [],
} as const satisfies Record<string, readonly string[]>;
export type KeptKind = keyof typeof keptKinds;
/** Kinds whose content is not XML. */
export const opaqueKinds: readonly KeptKind[] = ['image', 'package'];

/** What the drawing of a worksheet may refer to. */
export const drawingKinds: readonly string[] = [
  'chart',
  'chartEx',
  'image',
  'hyperlink',
  'diagramData',
  'diagramLayout',
  'diagramQuickStyle',
  'diagramColors',
  'diagramDrawing',
];

/** Bytes can come from another realm, so their class says nothing. */
export const isBytes = (content: KeptPart['content']): content is Uint8Array =>
  !Array.isArray(content);

/** The range that a slot for a source or place holds. Undefined for any other text. */
export function slotRange(text: string): Range | undefined {
  try {
    return Range.parseCorners(text);
  } catch {
    return undefined;
  }
}

/** The images that each drawing shows. Undefined if one of them has changed, since the
 * images are written in place of the drawing then. */
export function shownImages(
  drawings: readonly KeptDrawing[],
  images: readonly ImagePlacement[],
): (ImagePlacement[] | undefined)[] {
  const byValue = new Map<string, ImagePlacement[]>();
  if (drawings.some(({ pictures }) => pictures))
    for (const image of images) {
      const key = JSON.stringify(image.model);
      const equal = byValue.get(key);
      if (equal) equal.push(image);
      else byValue.set(key, [image]);
    }
  return drawings.map(({ pictures = [] }) => {
    const found = pictures.map((model) => byValue.get(JSON.stringify(model))?.shift());
    const shown = found.filter((image) => image !== undefined);
    return shown.length === found.length ? shown : undefined;
  });
}

/** SmartArt data names its drawn copy by an ID of the drawing that holds the object.
 * The part has a relationship slot for it, so each object needs a part of its own. */
export function drawnCopies({ kind, content }: KeptPart): string[] {
  if (kind !== 'diagramData' || isBytes(content)) return [];
  return content.flatMap((item) =>
    typeof item !== 'string' && item.slot === 'relationship' ? [item.id] : [],
  );
}

/** The cache of a pivot table. Undefined unless there is exactly one. */
export function pivotCache({ relationships }: KeptPart): KeptPart | undefined {
  const [cache, other] = relationships.flatMap(({ target }) =>
    'kind' in target && target.kind === 'pivotCacheDefinition' ? [target] : [],
  );
  return other ? undefined : cache;
}

/** A part of the file that the model does not interpret. Two references to one part share the
 * object, and it is written once. The writer chooses its path. */
export interface KeptPart {
  readonly kind: KeptKind;
  readonly content: KeptXml | Uint8Array;
  /** The file name extension of an image. */
  readonly extension?: string;
  readonly relationships: readonly KeptRelationship[];
  /** A chart that depends on the defaults of Excel 2007. */
  readonly excel2007?: true;
  /** What a pivot table shows, for getPivotTables. The content alone is written. */
  readonly pivot?: PivotSummary;
}

export interface PivotSummary {
  readonly name: string;
  /** The range of the body, as the file states it. */
  readonly area: string;
  readonly source?: PivotSource;
  readonly rows: readonly string[];
  readonly columns: readonly string[];
  readonly filters: readonly string[];
  readonly values: readonly PivotValue[];
}

export interface KeptRelationship {
  /** The ID that the markup of the owner uses. */
  readonly id: string;
  readonly target:
    | KeptPart
    /** An image of the workbook, as in a placement. */
    | { readonly imageId: number }
    /** A hyperlink. One that is not external names a place in the workbook. */
    | { readonly link: string; readonly external: boolean };
}

/** What was read of a chart, beside its markup. The corners in the anchor place it. */
export interface KeptChart extends Pick<ObjectRange, 'editAs' | 'ext'> {
  readonly options: LoadedChartOptions;
}

/** The same for a shape. */
export interface KeptShape extends Pick<ObjectRange, 'editAs' | 'ext'> {
  readonly options: LoadedShapeOptions;
}

/** An anchor with a chart, shape or other object that is no plain picture. */
export interface KeptDrawing {
  /** How many of the worksheet images lie below it. */
  readonly index: number;
  /** The anchor. The root around it binds the prefixes xdr, a and r. */
  readonly xml: KeptXml;
  /** IDs that pictures cannot use, because connectors refer to shapes by ID. */
  readonly shapeIds: readonly number[];
  readonly relationships: readonly KeptRelationship[];
  /** The images of the worksheet that this drawing shows, such as one inside a group.
   * If one of them has changed, the images are written instead. */
  readonly pictures?: readonly ImagePlacementModel[];
  /** Set if the anchor holds a chart directly, so not for one inside a group. */
  readonly chart?: KeptChart;
  /** The same for a shape or text box. */
  readonly shape?: KeptShape;
}

/** Content of a loaded worksheet that is written again but has no other place in the model. */
export interface PreservedContent {
  readonly drawings?: readonly KeptDrawing[];
  /** Pivot tables that show the same data share the object of their cache. */
  readonly pivotTables?: readonly KeptPart[];
}
