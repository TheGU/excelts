import { columnLabel } from '../core/address.js';
import type { AddedChart } from '../core/chart.js';
import type {
  ChartAxis,
  ChartColor,
  ChartOptions,
  ChartSeries,
  ChartText,
  ChartType,
} from '../core/chart-options.js';
import { captureRange } from '../core/position.js';
import type { KeptDrawing, KeptPart } from '../core/preserved.js';
import type { Worksheet } from '../core/worksheet.js';
import { ChartData, type ChartSource } from './chart-data.js';
import { anchorEnds } from './drawing.js';
import { chartMain, drawingMain, escapeAttribute, escapeText } from './xml.js';

/** The element that holds the series of each type. */
export const chartGroups: Readonly<Record<ChartType, string>> = {
  column: 'barChart',
  bar: 'barChart',
  line: 'lineChart',
  area: 'areaChart',
  pie: 'pieChart',
  doughnut: 'doughnutChart',
  scatter: 'scatterChart',
};

const flag = (value: boolean | undefined) => (value ? 1 : 0);
const themeColors = [
  'bg1',
  'tx1',
  'bg2',
  'tx2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
];

/** A cell color in the terms of a drawing. As in cells, the alpha digits have no effect. */
export function fillXml({ argb, theme, tint = 0 }: ChartColor): string {
  const [name, value] =
    argb === undefined ? ['schemeClr', themeColors[theme ?? 1]] : ['srgbClr', argb.slice(-6)];
  const share = (part: number) => Math.round(part * 100000);
  const shade = !tint
    ? ''
    : `<a:lumMod val="${share(1 - Math.abs(tint))}"/>` +
      (tint > 0 ? `<a:lumOff val="${share(tint)}"/>` : '');
  const color = shade
    ? `<a:${name} val="${value}">${shade}</a:${name}>`
    : `<a:${name} val="${value}"/>`;
  return `<a:solidFill>${color}</a:solidFill>`;
}

const upright = '<a:bodyPr/>';
const turned = '<a:bodyPr rot="-5400000" vert="horz"/>';
const paragraph = '<a:pPr><a:defRPr/></a:pPr>';

/** Excel shows an empty title as "Chart Title", so there is none for an empty text. */
function titleXml(title: ChartText | undefined, data: ChartData, body = upright): string {
  if (!title) return '';
  if (typeof title !== 'string') {
    const look =
      body === upright
        ? ''
        : `<c:txPr>${body}<a:lstStyle/><a:p>${paragraph}<a:endParaRPr lang="en-US"/></a:p></c:txPr>`;
    return `<c:title><c:tx>${data.text(title.ref)}</c:tx><c:overlay val="0"/>${look}</c:title>`;
  }
  const lines = title.split(/\r\n|\r|\n/).map((line) => {
    const run = line
      ? `<a:r><a:rPr lang="en-US"/><a:t>${escapeText(line)}</a:t></a:r>`
      : '<a:endParaRPr lang="en-US"/>';
    return `<a:p>${paragraph}${run}</a:p>`;
  });
  return `<c:title><c:tx><c:rich>${body}<a:lstStyle/>${lines.join('')}</c:rich></c:tx><c:overlay val="0"/></c:title>`;
}

const noMarker = '<c:marker><c:symbol val="none"/></c:marker>';
/** The color, lines and markers of a series. */
function lookXml(options: ChartOptions, color: ChartColor | undefined): string {
  const { type } = options;
  const fill = color && fillXml(color);
  if (type !== 'line' && type !== 'scatter')
    return (
      (fill ? `<c:spPr>${fill}</c:spPr>` : '') +
      (chartGroups[type] === 'barChart' ? '<c:invertIfNegative val="0"/>' : '')
    );
  const lines = type === 'line' || options.lines;
  const line = !lines
    ? '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>'
    : fill
      ? `<c:spPr><a:ln w="28575" cap="rnd">${fill}</a:ln></c:spPr>`
      : '';
  if (!(options.markers ?? type === 'scatter')) return line + noMarker;
  // Without a marker element, Excel chooses a symbol for each series.
  return line + (fill ? `<c:marker><c:spPr>${fill}<a:ln>${fill}</a:ln></c:spPr></c:marker>` : '');
}

function labelsXml({ type, dataLabels: labels }: ChartOptions): string {
  if (!labels?.value && !labels?.percent && !labels?.category && !labels?.series) return '';
  // Excel takes a missing flag as set.
  const flags = {
    LegendKey: false,
    Val: labels.value,
    CatName: labels.category,
    SerName: labels.series,
    Percent: labels.percent,
    BubbleSize: false,
  };
  const shown = Object.entries(flags).map(
    ([name, value]) => `<c:show${name} val="${flag(value)}"/>`,
  );
  const round = type === 'pie' || type === 'doughnut';
  const leader = round ? '<c:showLeaderLines val="1"/>' : '';
  return `<c:dLbls>${shown.join('')}${leader}</c:dLbls>`;
}

function seriesXml(
  options: ChartOptions,
  { name, categories, values, color }: ChartSeries,
  index: number,
  data: ChartData,
): string {
  const scatter = options.type === 'scatter';
  const [cat, val] = scatter ? ['xVal', 'yVal'] : ['cat', 'val'];
  const title =
    name === undefined
      ? ''
      : `<c:tx>${typeof name === 'string' ? `<c:v>${escapeText(name)}</c:v>` : data.text(name.ref)}</c:tx>`;
  return [
    `<c:ser><c:idx val="${index}"/><c:order val="${index}"/>`,
    title,
    lookXml(options, color),
    labelsXml(options),
    categories === undefined ? '' : `<c:${cat}>${data.labels(categories)}</c:${cat}>`,
    `<c:${val}>${data.numbers(values)}</c:${val}>`,
    // Excel draws a curve if this is missing.
    scatter || options.type === 'line' ? '<c:smooth val="0"/>' : '',
    '</c:ser>',
  ].join('');
}

// The two axes refer to each other and the series to both. The numbers count only inside the part.
const axisIds = '<c:axId val="1"/><c:axId val="2"/>';

function groupXml(options: ChartOptions, data: ChartData): string {
  const { type, stacked } = options;
  const group = chartGroups[type];
  const bars = group === 'barChart';
  const plain = bars ? 'clustered' : 'standard';
  const grouping = stacked === 'percent' ? 'percentStacked' : stacked ? 'stacked' : plain;
  // A pie has a color for each point, and Excel does the same if this is missing.
  const colors = (vary: 0 | 1) => `<c:varyColors val="${vary}"/>`;
  const starts: Readonly<Record<string, string>> = {
    barChart: `<c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping}"/>${colors(0)}`,
    lineChart: `<c:grouping val="${grouping}"/>${colors(0)}`,
    areaChart: `<c:grouping val="${grouping}"/>${colors(0)}`,
    pieChart: colors(1),
    doughnutChart: colors(1),
    scatterChart: `<c:scatterStyle val="lineMarker"/>${colors(0)}`,
  };
  const ends: Readonly<Record<string, string>> = {
    barChart: (stacked ? '<c:overlap val="100"/>' : '') + axisIds,
    lineChart: '<c:marker val="1"/>' + axisIds,
    areaChart: axisIds,
    pieChart: '<c:firstSliceAng val="0"/>',
    doughnutChart: '<c:firstSliceAng val="0"/><c:holeSize val="50"/>',
    scatterChart: axisIds,
  };
  const series = options.series.map((item, index) => seriesXml(options, item, index, data));
  return `<c:${group}>${starts[group]}${series.join('')}${ends[group]}</c:${group}>`;
}

/** What differs between the two axes of a chart. */
interface AxisPlace {
  readonly element: 'catAx' | 'valAx';
  readonly id: 1 | 2;
  readonly vertical: boolean;
  /** Whether the other axis runs backwards, which moves this one to the other side. */
  readonly moved: boolean;
  readonly gridlines: boolean;
  /** The number format while the axis follows its cells. */
  readonly format: string;
  readonly between: 'between' | 'midCat';
}
function axisXml(axis: ChartAxis, place: AxisPlace, data: ChartData): string {
  const { min, max, majorUnit, numFmt, reverse } = axis;
  const { element, vertical, moved, id } = place;
  const side = vertical ? (moved ? 'r' : 'l') : moved ? 't' : 'b';
  const crossing = `<c:crossAx val="${3 - id}"/><c:crosses val="autoZero"/>`;
  return [
    `<c:${element}><c:axId val="${id}"/>`,
    `<c:scaling><c:orientation val="${reverse ? 'maxMin' : 'minMax'}"/>`,
    max === undefined ? '' : `<c:max val="${max}"/>`,
    min === undefined ? '' : `<c:min val="${min}"/>`,
    `</c:scaling><c:delete val="0"/><c:axPos val="${side}"/>`,
    (axis.gridlines ?? place.gridlines) ? '<c:majorGridlines/>' : '',
    titleXml(axis.title, data, vertical ? turned : upright),
    `<c:numFmt formatCode="${escapeAttribute(numFmt ?? place.format)}" sourceLinked="${flag(numFmt === undefined)}"/>`,
    '<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>',
    crossing,
    element === 'catAx'
      ? '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
      : `<c:crossBetween val="${place.between}"/>`,
    majorUnit === undefined ? '' : `<c:majorUnit val="${majorUnit}"/>`,
    `</c:${element}>`,
  ].join('');
}
function axesXml({ type, axes = {}, series, stacked }: ChartOptions, data: ChartData): string {
  if (type === 'pie' || type === 'doughnut') return '';
  const { category = {}, value = {} } = axes;
  const between = type === 'area' || type === 'scatter' ? 'midCat' : 'between';
  const [first] = series;
  return (
    axisXml(
      category,
      {
        element: type === 'scatter' ? 'valAx' : 'catAx',
        id: 1,
        vertical: type === 'bar',
        moved: !!value.reverse,
        gridlines: false,
        format: data.format(first?.categories),
        between,
      },
      data,
    ) +
    axisXml(
      value,
      {
        element: 'valAx',
        id: 2,
        vertical: type !== 'bar',
        moved: !!category.reverse,
        gridlines: true,
        format: stacked === 'percent' ? '0%' : data.format(first?.values),
        between,
      },
      data,
    )
  );
}

/** The chart part. It states what applications assume in different ways if it is missing. */
function chartXml(options: ChartOptions, data: ChartData, date1904: boolean): string {
  const { title, legend = 'bottom' } = options;
  return [
    `<c:chartSpace xmlns:c="${chartMain}" xmlns:a="${drawingMain}">`,
    date1904 ? '<c:date1904 val="1"/>' : '',
    '<c:roundedCorners val="0"/><c:chart>',
    titleXml(title, data),
    `<c:autoTitleDeleted val="${flag(!title)}"/>`,
    `<c:plotArea><c:layout/>${groupXml(options, data)}${axesXml(options, data)}</c:plotArea>`,
    legend === false
      ? ''
      : `<c:legend><c:legendPos val="${legend[0]}"/><c:overlay val="0"/></c:legend>`,
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>',
  ].join('');
}

/** Describes a new chart like one of a loaded file, so that both take the same way out. */
export function chartDrawing(
  { type, options, range }: AddedChart,
  sheet: Worksheet,
  id: number,
  source: ChartSource,
): Pick<KeptDrawing, 'xml' | 'relationships'> {
  captureRange(range, sheet, 'chart');
  const [open, close] = anchorEnds(sheet, range);
  const { nativeCol, nativeRow } = range.tl;
  const place = columnLabel(nativeCol + 1) + (nativeRow + 1);
  const data = new ChartData(sheet, source, `The ${type} chart at ${place} of ${sheet.name}`);
  const part: KeptPart = {
    kind: 'chart',
    content: [chartXml(options, data, source.date1904)],
    relationships: [],
  };
  const { altText } = options;
  const descr = altText ? ` descr="${escapeAttribute(altText)}"` : '';
  return {
    xml: [
      `${open}<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart ${id}"${descr}/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>`,
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>',
      `<a:graphic><a:graphicData uri="${chartMain}"><c:chart xmlns:c="${chartMain}"`,
      { slot: 'relationship', attribute: 'r:id', id: 'chart' },
      `/></a:graphicData></a:graphic></xdr:graphicFrame>${close}`,
    ],
    relationships: [{ id: 'chart', target: part }],
  };
}
