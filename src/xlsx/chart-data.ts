import type { Cell } from '../core/cell.js';
import { chartReference } from '../core/chart-options.js';
import { dateSerial, isDate } from '../core/date.js';
import { ValueType } from '../core/enums.js';
import { Range } from '../core/range.js';
import { quotedSheetName } from '../core/sheet-name.js';
import { displayText, type StoredCellValue } from '../core/value.js';
import type { Worksheet } from '../core/worksheet.js';
import { escapeAttribute, escapeText } from './xml.js';

export interface ChartSource {
  readonly sheets: readonly Worksheet[];
  readonly date1904: boolean;
  /** Whether the rows are gone, as in a streamed workbook. */
  readonly streamed: boolean;
}

type Point = string | number | boolean | undefined;

function point(value: StoredCellValue, date1904: boolean): Point {
  if (value === null) return undefined;
  if (typeof value === 'number') return Number.isFinite(value) ? value : undefined;
  if (typeof value !== 'object') return value;
  if (isDate(value)) return point(dateSerial(value, date1904), date1904);
  if ('error' in value || 'sharedString' in value) return undefined;
  if ('formula' in value || 'sharedFormula' in value) return point(value.result ?? null, date1904);
  if ('hyperlink' in value) return point(value.text, date1904);
  return displayText(value);
}

const general = 'General';
function numberFormat(cell: Cell, value: StoredCellValue): string {
  // The writer gives a date without a format this built-in one.
  const code = cell.numFmt || (isDate(value) ? 'mm-dd-yy' : general);
  // Excel shows it in the order of the system and names it like this in a chart.
  return code === 'mm-dd-yy' ? 'm/d/yyyy' : code;
}

/** The cells between two corners that a chart shows. It leaves out hidden ones. */
function* visible(sheet: Worksheet, { top, left, bottom, right }: Range) {
  for (let col = left; col <= right; col++) {
    if (sheet.existingColumn(col)?.hidden) continue;
    for (let number = top; number <= bottom; number++) {
      const row = sheet.findRow(number);
      if (row?.hidden) continue;
      // Looking up a cell must not create it. The rest of a merged area is empty.
      const cell = row?.storedCell(col);
      yield cell?.type === ValueType.Merge ? undefined : cell;
    }
  }
}

/** The values of a reference at the time of the save. */
class Points {
  readonly #values: Point[] = [];
  /** Only for the cells that differ from the first one. */
  readonly #formats = new Map<number, string>();
  #count = 0;
  format = general;
  hasText = false;

  constructor(cells: Iterable<Cell | undefined>, date1904: boolean) {
    for (const cell of cells) {
      const index = this.#count++;
      if (!cell) continue;
      const stored = cell.valueSnapshot;
      const value = point(stored, date1904);
      const format = numberFormat(cell, stored);
      if (!index) this.format = format;
      if (value === undefined) continue;
      if (typeof value === 'string') this.hasText = true;
      this.#values[index] = value;
      if (format !== this.format) this.#formats.set(index, format);
    }
  }
  get numbers(): string {
    // As in Excel, a text counts as zero.
    const points = this.#xml((value, index) => {
      const format = this.#formats.get(index);
      const attribute = format === undefined ? '' : ` formatCode="${escapeAttribute(format)}"`;
      return `${attribute}><c:v>${typeof value === 'string' ? 0 : Number(value)}`;
    });
    return `<c:numCache><c:formatCode>${escapeText(this.format)}</c:formatCode>${points}</c:numCache>`;
  }
  get texts(): string {
    const points = this.#xml((value) => {
      const text = typeof value === 'boolean' ? String(value).toUpperCase() : String(value);
      return `><c:v>${escapeText(text)}`;
    });
    return `<c:strCache>${points}</c:strCache>`;
  }
  #xml(content: (value: NonNullable<Point>, index: number) => string): string {
    const points = [`<c:ptCount val="${this.#count}"/>`];
    // Unset items are holes, which forEach passes over.
    this.#values.forEach((value, index) => {
      if (value !== undefined)
        points.push(`<c:pt idx="${index}"${content(value, index)}</c:v></c:pt>`);
    });
    return points.join('');
  }
}

/** Resolves the references of one chart and reads the cells behind them. */
export class ChartData {
  // Most series share their categories.
  readonly #known = new Map<string, Points | undefined>();

  constructor(
    private readonly sheet: Worksheet,
    private readonly source: ChartSource,
    /** Names the chart in an error. */
    private readonly chart: string,
  ) {}

  #resolve(reference: string, single = false) {
    const { sheetName, top, left, bottom, right } = chartReference(reference);
    const key = sheetName?.toLowerCase();
    const sheet =
      key === undefined
        ? this.sheet
        : this.source.sheets.find(({ name }) => name.toLowerCase() === key);
    if (!sheet)
      throw new RangeError(`${this.chart} refers to a worksheet that does not exist: ${sheetName}`);
    let range = new Range(top, left, bottom, right);
    // The file has the text of a merged area only in its first cell.
    const merge = single && sheet.mergedRanges.find((area) => area.intersects(range));
    if (merge) range = new Range(merge.top, merge.left, merge.top, merge.left);
    const formula = quotedSheetName(sheet.name, /^\w+$/) + '!' + range.$shortRange;
    return { sheet, range, formula: `<c:f>${escapeText(formula)}</c:f>` };
  }
  #points(reference: string): Points | undefined {
    if (this.source.streamed) return undefined;
    let points = this.#known.get(reference);
    if (!points) {
      const { sheet, range } = this.#resolve(reference);
      points = new Points(visible(sheet, range), this.source.date1904);
      this.#known.set(reference, points);
    }
    return points;
  }
  /** The number format of the first cell. */
  format(reference: string | undefined): string {
    return (reference !== undefined && this.#points(reference)?.format) || general;
  }

  numbers(reference: string): string {
    const { formula } = this.#resolve(reference);
    return `<c:numRef>${formula}${this.#points(reference)?.numbers ?? ''}</c:numRef>`;
  }
  /** Categories are texts as soon as one of the cells holds a text. */
  labels(reference: string): string {
    const points = this.#points(reference);
    if (!points?.hasText) return this.numbers(reference);
    return `<c:strRef>${this.#resolve(reference).formula}${points.texts}</c:strRef>`;
  }
  /** A single cell. Its text also shows while the cell is hidden. */
  text(reference: string): string {
    const { sheet, range, formula } = this.#resolve(reference, true);
    const cell = sheet.findRow(range.top)?.storedCell(range.left);
    const cache = this.source.streamed ? '' : new Points([cell], this.source.date1904).texts;
    return `<c:strRef>${formula}${cache}</c:strRef>`;
  }
}
