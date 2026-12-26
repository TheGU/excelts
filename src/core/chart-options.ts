import { Range } from './dimensions.js';
import { settingsReader, type DrawingColor, type Reader } from './settings.js';

/** What decides how each type is drawn and which settings it has. */
const typeTraits = {
  column: { axes: true, stacks: true },
  bar: { axes: true, stacks: true },
  line: { axes: true, stacks: true },
  area: { axes: true, stacks: true },
  pie: { axes: false, stacks: false },
  doughnut: { axes: false, stacks: false },
  scatter: { axes: true, stacks: false },
} as const;
export type ChartType = keyof typeof typeTraits;
export const legendPositions = ['right', 'left', 'top', 'bottom'] as const;

/** A text, or a cell that holds it. */
export type ChartText = string | { readonly ref: string };
/** An `argb` or `theme` color, as in a cell font. */
export type ChartColor = DrawingColor;
export interface ChartSeries {
  /** One row or column of cells, such as `B2:B13` or `'My data'!B2:B13`. For a scatter
   * chart, the y values. Without a sheet name, the cells are on the sheet of the chart. */
  readonly values: string;
  /** The labels of the values, or the x values of a scatter chart. */
  readonly categories?: string | undefined;
  readonly name?: ChartText | undefined;
  readonly color?: ChartColor | undefined;
}
export interface ChartAxis {
  readonly title?: ChartText | undefined;
  readonly min?: number | undefined;
  readonly max?: number | undefined;
  /** The distance between two labels. */
  readonly majorUnit?: number | undefined;
  readonly numFmt?: string | undefined;
  /** By default, only the value axis has grid lines. */
  readonly gridlines?: boolean | undefined;
  readonly reverse?: boolean | undefined;
}
export interface ChartDataLabels {
  readonly value?: boolean | undefined;
  /** Only for a pie or doughnut chart. */
  readonly percent?: boolean | undefined;
  readonly category?: boolean | undefined;
  readonly series?: boolean | undefined;
}
export interface ChartOptions {
  readonly type: ChartType;
  /** 1 to 255 series. A pie chart has one. */
  readonly series: readonly ChartSeries[];
  readonly title?: ChartText | undefined;
  readonly axes?:
    | {
        /** For a scatter chart, the x axis. */
        readonly category?: ChartAxis | undefined;
        readonly value?: ChartAxis | undefined;
      }
    | undefined;
  /** Put the series of a column, bar, line or area chart on top of each other. */
  readonly stacked?: boolean | 'percent' | undefined;
  /** By default, a line chart has only lines and a scatter chart only markers. */
  readonly markers?: boolean | undefined;
  /** Connect the points of a scatter chart. */
  readonly lines?: boolean | undefined;
  /** `'bottom'` by default. */
  readonly legend?: (typeof legendPositions)[number] | false | undefined;
  readonly dataLabels?: ChartDataLabels | undefined;
  /** Alternative text for screen readers. */
  readonly altText?: string | undefined;
}

export interface LoadedChartSeries extends Pick<ChartSeries, 'name' | 'categories'> {
  readonly values?: string | undefined;
}
/** What could be read of a loaded chart. A reference keeps the text it has in the file. */
export interface LoadedChartOptions extends Pick<
  ChartOptions,
  'title' | 'axes' | 'stacked' | 'legend'
> {
  /** `'other'` stands for combined charts and for types that `addChart` does not know. */
  readonly type: ChartType | 'other';
  readonly series: readonly LoadedChartSeries[];
}

export const maxSeries = 255;

const { invalid, settings, needed, checked, text, flag, number, positive, oneOf, color } =
  settingsReader('chart');

const format: Reader<string> = (value, name) => {
  const code = text(value, name);
  if (!code) throw new RangeError(invalid(name, 'expected a number format'));
  return code;
};
const chartText =
  (cell: Reader<string>): Reader<ChartText> =>
  (value, name) => {
    if (typeof value === 'string') return text(value, name);
    return needed(settings<{ ref: string }>(value, name, { ref: cell }), name, ['ref']);
  };

/** The cells that a reference names. The sheet is undefined for the one of the chart. */
export function chartReference(reference: string) {
  const { sheetName, top, left, bottom, right } = new Range(reference);
  return { sheetName, top, left, bottom, right };
}
const cells: Reader<string> = (value, name) => {
  const reference = text(value, name);
  const { top, left, bottom, right } = checked(name, () => chartReference(reference));
  if (top !== bottom && left !== right)
    throw new RangeError(invalid(name, 'expected one row or one column'));
  return reference;
};
const cell: Reader<string> = (value, name) => {
  const reference = cells(value, name);
  const { top, left, bottom, right } = chartReference(reference);
  if (top !== bottom || left !== right) throw new RangeError(invalid(name, 'expected one cell'));
  return reference;
};

const axis: Reader<ChartAxis> = (value, name) => {
  const result = settings<ChartAxis>(value, name, {
    title: chartText(cell),
    min: number,
    max: number,
    majorUnit: positive,
    numFmt: format,
    gridlines: flag,
    reverse: flag,
  });
  const { min, max } = result;
  if (min !== undefined && max !== undefined && min >= max)
    throw new RangeError(invalid(name + '.max', 'expected a number above min'));
  return result;
};
const stacked: Reader<boolean | 'percent'> = (value, name) => {
  if (typeof value !== 'boolean' && value !== 'percent')
    throw new TypeError(invalid(name, "expected true, false or 'percent'"));
  return value;
};
const legend: Reader<NonNullable<ChartOptions['legend']>> = (value, name) =>
  value === false ? value : oneOf(legendPositions, value, name);
const types = Object.keys(typeTraits) as ChartType[];
function list<T>(value: unknown, name: string, read: Reader<T>): readonly T[] {
  if (!Array.isArray(value)) throw new TypeError(invalid(name, 'expected an array'));
  if (value.length > maxSeries)
    throw new RangeError(invalid(name, `expected at most ${maxSeries} series`));
  return Object.freeze(Array.from(value, (item, i) => read(item, `${name}[${i}]`)));
}

function checkType(options: ChartOptions): void {
  const { type, series, axes, dataLabels, markers, lines } = options;
  const { axes: hasAxes, stacks } = typeTraits[type];
  const refuse = (name: string) => {
    throw new RangeError(`A ${type} chart cannot have the setting ${name}`);
  };
  if (!series.length) throw new RangeError(invalid('series', 'expected at least one series'));
  if (type === 'pie' && series.length > 1)
    throw new RangeError(invalid('series', 'a pie chart has one series'));
  if (options.stacked && !stacks) refuse('stacked');
  if (markers !== undefined && type !== 'line' && type !== 'scatter') refuse('markers');
  if (lines !== undefined && type !== 'scatter') refuse('lines');
  if (type === 'scatter' && markers === false && !lines)
    throw new RangeError(invalid('markers', 'a scatter chart needs markers or lines'));
  if (axes && !hasAxes) refuse('axes');
  // The labels of other category axes stand side by side, without a scale.
  if (type !== 'scatter')
    for (const key of ['min', 'max', 'majorUnit'] as const)
      if (axes?.category?.[key] !== undefined) refuse('axes.category.' + key);
  if (dataLabels?.percent && hasAxes) refuse('dataLabels.percent');
}

/** A checked and frozen copy of the options of a new chart. */
export function chartOptions(input: unknown): ChartOptions {
  const options = needed(
    settings<ChartOptions>(input, '', {
      type: (value, name) => oneOf(types, value, name),
      title: chartText(cell),
      series: (value, name) =>
        list(value, name, (item, place) =>
          needed(
            settings<ChartSeries>(item, place, {
              name: chartText(cell),
              categories: cells,
              values: cells,
              color,
            }),
            place,
            ['values'],
          ),
        ),
      axes: (value, name) =>
        settings<NonNullable<ChartOptions['axes']>>(value, name, { category: axis, value: axis }),
      stacked,
      markers: flag,
      lines: flag,
      legend,
      dataLabels: (value, name) =>
        settings<ChartDataLabels>(value, name, {
          value: flag,
          percent: flag,
          category: flag,
          series: flag,
        }),
      altText: text,
    }),
    '',
    ['type', 'series'],
  );
  checkType(options);
  return options;
}

/** A frozen copy with other fields, without those that are undefined. The same record if
 * nothing changes. */
function changed<T extends object>(record: T, fields: Partial<T>): T {
  const keys = Object.keys(fields) as (keyof T)[];
  if (keys.every((key) => fields[key] === record[key])) return record;
  const next: Partial<T> = { ...record, ...fields };
  for (const key of keys) if (next[key] === undefined) delete next[key];
  return Object.freeze(next as T);
}

type Move = (reference: string) => string | undefined;

/** The options with every reference replaced, or undefined without any series left. One that
 * has lost its cells is left out, and so is a series without values. Excel would show #REF!
 * there, which `addChart` cannot take. */
export function movedChartOptions<T extends ChartOptions | LoadedChartOptions>(
  options: T,
  move: Move,
): T | undefined {
  const text = (value: ChartText | undefined): ChartText | undefined => {
    if (value === undefined || typeof value === 'string') return value;
    const ref = move(value.ref);
    return ref === undefined ? ref : changed(value, { ref });
  };
  const cells = (value: string | undefined) => (value === undefined ? value : move(value));
  const axis = (value: ChartAxis | undefined) =>
    value && changed(value, { title: text(value.title) });

  const { title, series, axes } = options;
  const moved = series.flatMap((item): LoadedChartSeries[] => {
    const { name, categories, values } = item;
    const next = cells(values);
    if (next === undefined && values !== undefined) return [];
    return [
      changed<LoadedChartSeries>(item, {
        name: text(name),
        categories: cells(categories),
        values: next,
      }),
    ];
  });
  if (series.length && !moved.length) return undefined;
  const same = moved.length === series.length && moved.every((item, i) => item === series[i]);
  // Each series of a new chart that is still here has its values.
  return changed<ChartOptions | LoadedChartOptions>(options, {
    title: text(title),
    series: same ? series : Object.freeze(moved),
    axes: axes && changed(axes, { category: axis(axes.category), value: axis(axes.value) }),
  }) as T;
}

/** The same for what was read of a loaded chart. Its references can have any form. */
export function loadedChartOptions(input: unknown): LoadedChartOptions {
  const anyText = chartText(text);
  const titled: Reader<ChartAxis> = (value, name) =>
    settings<Pick<ChartAxis, 'title'>>(value, name, { title: anyText });
  return needed(
    settings<LoadedChartOptions>(input, '', {
      type: (value, name) => oneOf([...types, 'other'], value, name),
      title: anyText,
      series: (value, name) =>
        list(value, name, (item, place) =>
          settings<LoadedChartSeries>(item, place, {
            name: anyText,
            categories: text,
            values: text,
          }),
        ),
      axes: (value, name) =>
        settings<NonNullable<ChartOptions['axes']>>(value, name, {
          category: titled,
          value: titled,
        }),
      stacked,
      legend,
    }),
    '',
    ['type', 'series'],
  );
}
