import {
  chartOptions,
  loadedChartOptions,
  movedChartOptions,
  type ChartOptions,
  type ChartType,
  type LoadedChartOptions,
} from './chart-options.js';
import { checkedPlace, LoadedObjects, plainRange, type DrawingPosition } from './drawn-object.js';
import { heldRecord, renew } from './held-record.js';
import { captureRange, checkedExtent, type ObjectRange } from './position.js';
import type { KeptChart, KeptXml } from './preserved.js';
import type { ReferenceMoves } from './reference-moves.js';
import type { Worksheet } from './worksheet.js';

/** Two corners, a corner and a size in pixels, or the range of another chart. */
export type ChartPosition = DrawingPosition;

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

/** A checked copy of what was read of a chart. The markup of its anchor must place it. */
export function checkedKeptChart(chart: KeptChart, xml: KeptXml): KeptChart {
  return {
    options: loadedChartOptions(chart.options),
    ...checkedPlace(chart, xml, 'chart'),
  };
}

/** The handles of the charts that a worksheet was loaded with. */
export const loadedCharts = (sheet: Worksheet): LoadedObjects<LoadedChart> =>
  new LoadedObjects(
    sheet,
    'chart',
    ({ chart }) => {
      if (!chart) return undefined;
      const { options } = chart;
      return {
        place: chart,
        handle: (range) => register({ loaded: true, type: options.type, options, range }),
      };
    },
    (handle, { chart }) => {
      if (chart) renew(handle, { options: chart.options });
    },
  );
