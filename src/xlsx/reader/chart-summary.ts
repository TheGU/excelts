import {
  legendPositions,
  loadedChartOptions,
  maxSeries,
  type ChartAxis,
  type ChartText,
  type ChartType,
  type LoadedChartOptions,
  type LoadedChartSeries,
} from '../../core/chart-options.js';
import { chartGroups } from '../chart.js';
import { chartMain, decodeText, drawingMain } from '../xml.js';
import { optional } from './budget.js';
import type { XmlNode } from './node.js';

/** A text that the options accept. A file can hold a longer or a broken one. */
function plain(text: string): string | undefined {
  const value = decodeText(text);
  return value && value.length <= 32_767 && value.isWellFormed() ? value : undefined;
}

/** Collects a text from its paragraphs, or the cell that a formula names. */
class TextReader {
  readonly #lines: string[] = [];
  #ref: string | undefined;

  close(path: string, { text }: XmlNode): void {
    if (path === 'tx/strRef/f') this.#ref ??= plain(text);
    else if (path === 'tx/v') this.#lines.push(text);
    else if (path === 'tx/rich/a:p/a:br') this.#add('\n');
    else if (/^tx\/rich\/a:p\/a:(r|fld)\/a:t$/.test(path)) this.#add(text);
  }
  open(path: string): void {
    if (path === 'tx/rich/a:p') this.#lines.push('');
  }
  #add(text: string): void {
    this.#lines.push((this.#lines.pop() ?? '') + text);
  }
  get value(): ChartText | undefined {
    return this.#ref === undefined ? plain(this.#lines.join('\n')) : { ref: this.#ref };
  }
}

interface Axis {
  id?: string;
  scale: boolean;
  title: TextReader;
}

/** Notes what a chart shows while its part is read. It sees each element once and looks
 * at no cached value. */
export class ChartSummary {
  // The names of the open elements below the chart element.
  readonly #path: string[] = [];
  // Elements inside a cache, which can hold a million points.
  #skipped = 0;
  readonly #title = new TextReader();
  readonly #groups: { name: string; bar?: string; grouping?: string; axes: string[] }[] = [];
  readonly #series: {
    name: TextReader;
    record: { -readonly [K in keyof LoadedChartSeries]: LoadedChartSeries[K] };
  }[] = [];
  readonly #axes: Axis[] = [];
  #legend: LoadedChartOptions['legend'] = false;

  open({ name, uri, attrs }: XmlNode): void {
    if (this.#skipped || name.endsWith('Cache')) {
      this.#skipped++;
      return;
    }
    this.#path.push(uri === chartMain ? name : uri === drawingMain ? 'a:' + name : '?');
    const [, chart, area, part, ...rest] = this.#path;
    if (chart !== 'chart' || !area) return;
    if (area === 'title') this.#title.open([part, ...rest].join('/'));
    if (area === 'legend') this.#openLegend(part, attrs.val);
    if (area !== 'plotArea' || !part) return;
    const inside = rest.join('/');
    if (part.endsWith('Chart')) this.#openGroup(part, inside, attrs.val);
    if (part.endsWith('Ax')) {
      if (!inside) this.#axes.push({ scale: part === 'valAx', title: new TextReader() });
      const axis = this.#axes.at(-1)!;
      if (inside === 'axId' && attrs.val) axis.id = attrs.val;
      if (rest[0] === 'title') axis.title.open(rest.slice(1).join('/'));
    }
  }
  #openLegend(part: string | undefined, value: string | undefined): void {
    // One in the top right corner has no name here.
    if (!part) this.#legend = 'right';
    if (part === 'legendPos')
      this.#legend = legendPositions.find((name) => name[0] === (value ?? 'r'));
  }
  #openGroup(name: string, inside: string, value: string | undefined): void {
    if (!inside) this.#groups.push({ name, axes: [] });
    const group = this.#groups.at(-1)!;
    if (inside === 'barDir' && value) group.bar = value;
    if (inside === 'grouping' && value) group.grouping = value;
    if (inside === 'axId' && value) group.axes.push(value);
    if (inside === 'ser') this.#series.push({ name: new TextReader(), record: {} });
  }

  close(node: XmlNode): void {
    if (this.#skipped) {
      this.#skipped--;
      return;
    }
    const [, chart, area, part, ...rest] = this.#path;
    this.#path.pop();
    if (chart !== 'chart' || !part) return;
    if (area === 'title') this.#title.close([part, ...rest].join('/'), node);
    if (area !== 'plotArea') return;
    if (part.endsWith('Ax') && rest[0] === 'title')
      this.#axes.at(-1)!.title.close(rest.slice(1).join('/'), node);
    if (part.endsWith('Chart') && rest[0] === 'ser') this.#closeSeries(rest.slice(1), node);
  }
  #closeSeries(path: readonly string[], node: XmlNode): void {
    const { name, record } = this.#series.at(-1)!;
    const [item, ref, formula] = path;
    if (item === 'tx') name.close(path.join('/'), node);
    if (formula !== 'f' || path.length !== 3 || !ref?.endsWith('Ref')) return;
    if (item === 'cat' || item === 'xVal') record.categories ??= plain(node.text);
    if (item === 'val' || item === 'yVal') record.values ??= plain(node.text);
  }

  #type(): LoadedChartOptions['type'] {
    const [group, other] = this.#groups;
    if (!group || other) return 'other';
    if (group.name === 'barChart') return group.bar === 'bar' ? 'bar' : 'column';
    const types = Object.entries(chartGroups) as [ChartType, string][];
    return types.find(([, name]) => name === group.name)?.[0] ?? 'other';
  }
  /** The titles of the axes that the first group of series uses. */
  #axisTitles(): LoadedChartOptions['axes'] {
    const wanted = new Set(this.#groups[0]?.axes);
    const found = new Map<string, Axis>();
    for (const axis of this.#axes)
      if (axis.id !== undefined && wanted.has(axis.id) && !found.has(axis.id))
        found.set(axis.id, axis);
    const used = Array.from(wanted).flatMap((id) => found.get(id) ?? []);
    // Both axes of a scatter chart have a scale. The first one is x.
    const category = used.find(({ scale }) => !scale) ?? used[0];
    const titled = (axis: Axis | undefined): ChartAxis | undefined => {
      const title = axis?.title.value;
      return title === undefined ? undefined : { title };
    };
    const axes = {
      category: titled(category),
      value: titled(used.find((axis) => axis !== category)),
    };
    return axes.category || axes.value ? axes : undefined;
  }
  get options(): LoadedChartOptions {
    const grouping = this.#groups[0]?.grouping;
    const type = this.#type();
    const options: LoadedChartOptions = {
      type,
      title: this.#title.value,
      series: this.#series
        .slice(0, maxSeries)
        .map(({ name, record }) => ({ ...record, name: name.value })),
      axes: this.#axisTitles(),
      stacked:
        grouping === 'percentStacked' ? 'percent' : grouping === 'stacked' ? true : undefined,
      legend: this.#legend,
    };
    return optional(() => loadedChartOptions(options)) ?? otherChart;
  }
}

/** Newer charts, such as a waterfall, are described in another way. */
export const otherChart: LoadedChartOptions = loadedChartOptions({ type: 'other', series: [] });
