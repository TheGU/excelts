import { Anchor } from './anchor.js';
import {
  chartOptions,
  loadedChartOptions,
  movedChartOptions,
  type ChartOptions,
  type ChartType,
  type LoadedChartOptions,
} from './chart-options.js';
import { heldRecord, renew } from './held-record.js';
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
import type { CornerSlot, KeptChart, KeptDrawing, KeptXml, PreservedContent } from './preserved.js';
import type { ReferenceMoves } from './reference-moves.js';
import type { Worksheet } from './worksheet.js';

interface CommonPosition {
  readonly tl: Corner;
  readonly editAs?: AnchorMode;
}
/** Two corners, a corner and a size in pixels, or the range of another chart. */
export type ChartPosition =
  | (CommonPosition & { readonly br: Corner })
  | (CommonPosition & { readonly ext: Extent })
  | ObjectRange;

interface CommonChart {
  /** Edit the corners to move the chart. */
  readonly range: ObjectRange;
}
/** A chart that `addChart` made. */
export interface AddedChart extends CommonChart {
  readonly loaded: false;
  readonly type: ChartType;
  /** A frozen copy. To change a chart, remove it and add another one. With `adjustReferences`,
   * inserted and deleted rows and columns replace it. */
  readonly options: ChartOptions;
}
/** A chart of a loaded file. It is written again as it was. */
export interface LoadedChart extends CommonChart {
  readonly loaded: true;
  readonly type: ChartType | 'other';
  /** Only what could be read. */
  readonly options: LoadedChartOptions;
}
export type Chart = AddedChart | LoadedChart;

/** A new chart in a worksheet model. */
export interface ChartModel {
  options: ChartOptions;
  range: ChartPosition;
  /** How many pictures of the worksheet lie below it. By default, all of them. */
  index?: number | undefined;
}

const charts = new WeakSet<Chart>();
export const isChart = (value: Chart): boolean => charts.has(value);
function register<T extends Chart>(chart: T): T {
  charts.add(chart);
  return heldRecord(chart, 'options');
}

const positionKeys = ['tl', 'br', 'ext', 'editAs'];

/** The range of a new object that has neither a rotation nor a link. */
export function plainRange(
  sheet: Worksheet,
  input: string | ChartPosition,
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

export function newChart(
  sheet: Worksheet,
  input: ChartOptions,
  position: string | ChartPosition,
): AddedChart {
  const options = chartOptions(input);
  return register({
    loaded: false,
    type: options.type,
    options,
    range: plainRange(sheet, position, 'chart'),
  });
}

/** Stage the references of a new chart. The result says whether the chart has any series
 * left, and is undefined if nothing changes. */
export function stageChart(
  chart: AddedChart,
  moves: ReferenceMoves,
  own: boolean,
): (() => boolean) | undefined {
  const options = movedChartOptions(chart.options, (reference) => moves.cells(reference, own));
  if (options === chart.options) return undefined;
  return () => {
    if (options) renew(chart, { options });
    return !!options;
  };
}

export function chartModel({ options, range }: AddedChart, sheet: Worksheet): ChartModel {
  captureRange(range, sheet, 'chart');
  const { tl, br, ext, editAs } = range;
  const start = { tl: tl.model, editAs };
  return {
    options: structuredClone(options),
    range: br ? { ...start, br: br.model } : { ...start, ext: checkedExtent(ext!, 'chart') },
  };
}
/** A chart of a model and how many pictures lie below it. */
export function restoreChart(sheet: Worksheet, input: ChartModel): [AddedChart, number] {
  if (!input || typeof input !== 'object') throw new TypeError('Expected a chart model');
  const { options, range, index } = input;
  if (index != null && (!Number.isSafeInteger(index) || index < 0))
    throw new RangeError('Invalid chart index');
  return [newChart(sheet, options, range), index ?? Infinity];
}

const isCorner = (item: KeptXml[number]): item is CornerSlot =>
  typeof item !== 'string' && item.slot === 'corner';

/** The range of a loaded chart, from the corners in the markup around it. */
function loadedRange({ editAs, ext }: KeptChart, xml: KeptXml, sheet?: Worksheet): ObjectRange {
  const corner = (name: CornerSlot['element']) => {
    const slot = xml.find((item): item is CornerSlot => isCorner(item) && item.element === name);
    return slot && (sheet ? new Anchor(sheet, slot) : new Anchor(slot));
  };
  const tl = corner('from');
  const br = corner('to');
  if (tl && br) return Object.freeze({ tl, editAs, br });
  if (tl && ext) return Object.freeze({ tl, editAs, ext });
  throw new RangeError('Expected the position of a chart');
}

/** A checked copy of what was read of a chart. The markup of its anchor must place it. */
export function checkedKeptChart({ options, editAs, ext }: KeptChart, xml: KeptXml): KeptChart {
  if (!anchorModes.includes(editAs)) throw new RangeError('Invalid chart positioning mode');
  const chart = {
    options: loadedChartOptions(options),
    editAs,
    ...(ext && { ext: Object.freeze(checkedExtent(ext, 'chart')) }),
  };
  loadedRange(chart, xml);
  return chart;
}

/** The handles of the charts that a worksheet was loaded with. */
export class LoadedCharts {
  readonly #handles = new WeakMap<KeptDrawing, LoadedChart>();

  constructor(private readonly sheet: Worksheet) {}

  list(content: PreservedContent | undefined): LoadedChart[] {
    return (content?.drawings ?? []).flatMap((drawing) => {
      const { chart, xml } = drawing;
      if (!chart) return [];
      let handle = this.#handles.get(drawing);
      if (!handle) {
        const { options } = chart;
        const range = loadedRange(chart, xml, this.sheet);
        handle = register({ loaded: true, type: options.type, options, range });
        this.#handles.set(drawing, handle);
      }
      return [handle];
    });
  }
  /** The content with each chart where its handle says. */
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
    captureRange(range, this.sheet, 'chart');
    return { ...drawing, xml };
  }
  /** Keep the handles after an edit of the sheet replaced the drawings one by one. */
  follow(before: PreservedContent | undefined, after: PreservedContent): void {
    for (const [i, drawing] of (before?.drawings ?? []).entries()) {
      const handle = this.#handles.get(drawing);
      const next = after.drawings?.[i];
      if (!handle || !next?.chart || next === drawing) continue;
      this.#handles.delete(drawing);
      this.#handles.set(next, handle);
      renew(handle, { options: next.chart.options });
      const { tl, br } = handle.range;
      for (const corner of next.xml.filter(isCorner)) {
        const anchor = corner.element === 'from' ? tl : br;
        if (anchor) anchor.model = corner;
      }
    }
  }
  /** The content without this chart. The same content if the chart is not in it. */
  without(content: PreservedContent | undefined, chart: LoadedChart): PreservedContent | undefined {
    const drawings = content?.drawings?.filter((item) => this.#handles.get(item) !== chart);
    if (!content || !drawings || drawings.length === content.drawings?.length) return content;
    const { drawings: _, ...rest } = content;
    if (drawings.length) return { ...rest, drawings };
    return Object.keys(rest).length ? rest : undefined;
  }
}
