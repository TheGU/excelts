import { columnLabel, MAX_COLUMNS, MAX_ROWS } from './address.js';
import { heldRecord, renew } from './held-record.js';
import type { KeptPart, PreservedContent } from './preserved.js';
import { Range } from './range.js';
import type { ReferenceMoves } from './reference-moves.js';
import { quotedSheetName } from './sheet-name.js';
import { moveBlock, moveRange, type GridSplice } from './splice.js';
import { checkText } from './value.js';
import type { Worksheet } from './worksheet.js';

const functions = {
  sum: 'Sum',
  count: 'Count',
  countNumbers: 'Count',
  average: 'Average',
  max: 'Max',
  min: 'Min',
  product: 'Product',
  stdDev: 'StdDev',
  stdDevP: 'StdDevp',
  var: 'Var',
  varP: 'Varp',
} as const;
export type PivotFunction = keyof typeof functions;
export const isPivotFunction = (value: string): value is PivotFunction =>
  Object.hasOwn(functions, value);
/** How Excel names a value that was given no name. */
export const defaultValueName = (summary: PivotFunction, field: string): string =>
  `${functions[summary]} of ${field}`;
export type PivotLayout = 'compact' | 'outline' | 'tabular';
/** A range with its sheet, such as `'Sales Data'!A1:D500`, or a table. */
export type PivotSource = string | { readonly table: string };

export interface PivotValueOptions {
  field: string;
  function?: PivotFunction;
  name?: string;
  numFmt?: string;
}
export interface PivotTableOptions {
  name?: string;
  /** The first cell of the body. Filters lie above it. */
  ref: string;
  source: PivotSource;
  rows?: readonly string[];
  columns?: readonly string[];
  filters?: readonly string[];
  values?: readonly PivotValueOptions[];
  layout?: PivotLayout;
  /** A style such as `PivotStyleMedium9`, or null for none. */
  style?: string | null;
  /** The column of totals at the right. */
  rowGrandTotals?: boolean;
  /** The row of totals at the bottom. */
  columnGrandTotals?: boolean;
}

export interface PivotValue {
  readonly field: string;
  readonly function: PivotFunction;
  readonly name: string;
  readonly numFmt?: string;
}
/** A pivot table that was added. It is also valid as input of `addPivotTable`. With
 * `adjustReferences`, inserted and deleted rows and columns change `ref` and `source`. */
export interface NewPivotTable {
  readonly name: string;
  readonly ref: string;
  readonly source: PivotSource;
  readonly rows: readonly string[];
  readonly columns: readonly string[];
  readonly filters: readonly string[];
  readonly values: readonly PivotValue[];
  readonly layout: PivotLayout;
  readonly style: string | null;
  readonly rowGrandTotals: boolean;
  readonly columnGrandTotals: boolean;
  readonly loaded?: never;
}
/** What can be read of a pivot table in a loaded file. */
export interface LoadedPivotTable {
  readonly name: string;
  readonly ref: string;
  readonly source?: PivotSource;
  readonly rows: readonly string[];
  readonly columns: readonly string[];
  readonly filters: readonly string[];
  readonly values: readonly PivotValue[];
  readonly loaded: true;
}
export type PivotTable = NewPivotTable | LoadedPivotTable;

/** A range source in its parts. */
export function sourceRange(source: string): { sheet: string; range: Range } {
  const at = source.lastIndexOf('!');
  if (at < 1) throw new RangeError('A pivot source range needs its sheet, such as Data!A1:D9');
  let sheet = source.slice(0, at);
  if (sheet.length > 1 && sheet.startsWith("'") && sheet.endsWith("'"))
    sheet = sheet.slice(1, -1).replaceAll("''", "'");
  return { sheet, range: Range.parseCorners(source.slice(at + 1)) };
}
export const rangeSource = (sheet: string, range: Range): string =>
  quotedSheetName(sheet, /^\w+$/) + '!' + range.range;

function record(value: unknown, keys: readonly string[], what: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value))
    throw new TypeError(`Expected ${what}`);
  const unknown = Object.keys(value).find((key) => !keys.includes(key));
  if (unknown !== undefined) throw new TypeError(`Unknown setting of ${what}: ${unknown}`);
  return value as Record<string, unknown>;
}
// Excel holds 255 characters in the name of a pivot table or field.
function text(value: unknown, what: string): string {
  if (typeof value !== 'string') throw new TypeError(`Expected ${what}`);
  checkText(value);
  if (!value || value.length > 255) throw new RangeError(`Invalid length of ${what}`);
  return value;
}
function list<T>(value: unknown, item: (value: unknown) => T): readonly T[] {
  if (value === undefined || value === null) return Object.freeze([]);
  if (!Array.isArray(value)) throw new TypeError('Expected an array of pivot fields');
  if (value.length > MAX_COLUMNS) throw new RangeError('Too many pivot fields');
  return Object.freeze(Array.from(value, item));
}
function choice<T extends string>(value: unknown, choices: readonly T[], fallback: T): T {
  if (value === undefined || value === null) return fallback;
  const found = choices.find((item) => item === value);
  if (!found) throw new RangeError(`Expected one of ${choices.join(', ')}`);
  return found;
}
function flag(value: unknown): boolean {
  if (value === undefined || value === null) return true;
  if (typeof value !== 'boolean') throw new TypeError('Expected a boolean');
  return value;
}
function checkedSource(value: unknown): PivotSource {
  if (typeof value !== 'string') {
    const { table } = record(value, ['table'], 'a pivot source');
    return Object.freeze({ table: text(table, 'a table name') });
  }
  checkText(value);
  const { sheet, range } = sourceRange(value);
  if (range.top === range.bottom)
    throw new RangeError('A pivot source needs a header row and a data row');
  return rangeSource(sheet, range);
}
const pivotStyle = /^PivotStyle(Light|Medium|Dark)([1-9]|1\d|2[0-8])$/;
function checkedStyle(value: unknown): string | null {
  if (value === undefined) return 'PivotStyleLight16';
  if (value === null) return null;
  if (typeof value !== 'string' || !pivotStyle.test(value))
    throw new RangeError('Unknown pivot table style');
  return value;
}

const settings = [
  'name',
  'ref',
  'source',
  'rows',
  'columns',
  'filters',
  'values',
  'layout',
  'style',
  'rowGrandTotals',
  'columnGrandTotals',
];

/** Check everything that does not depend on cells, and fill in the defaults. */
function checkedPivotTable(options: unknown, fallbackName: () => string): NewPivotTable {
  const input = record(options, settings, 'a pivot table');
  const field = (value: unknown) => text(value, 'a field name');
  const rows = list(input.rows, field),
    columns = list(input.columns, field),
    filters = list(input.filters, field);
  const used = new Set<string>();
  for (const name of [...rows, ...columns, ...filters]) {
    if (used.has(name.toLowerCase()))
      throw new RangeError(`Field ${name} can be in only one of rows, columns and filters`);
    used.add(name.toLowerCase());
  }
  const values = list(input.values, (value) => {
    const given = record(value, ['field', 'function', 'name', 'numFmt'], 'a pivot value');
    return {
      field: field(given.field),
      function: choice(given.function, Object.keys(functions) as PivotFunction[], 'sum'),
      name: given.name == null ? undefined : text(given.name, 'a value name'),
      numFmt: given.numFmt == null ? undefined : text(given.numFmt, 'a number format'),
    };
  });
  if (!used.size && !values.length) throw new RangeError('A pivot table needs at least one field');
  for (const value of values) used.add(value.field.toLowerCase());

  // Excel refuses a value that has the name of a field or of another value.
  const taken = new Set<string>();
  for (const { name } of values) {
    if (name === undefined) continue;
    const key = name.toLowerCase();
    if (used.has(key)) throw new RangeError(`A value cannot have a field name: ${name}`);
    if (taken.has(key)) throw new RangeError(`Value name used more than once: ${name}`);
    taken.add(key);
  }
  const named = values.map(({ field, function: summary, name, numFmt }) => {
    if (name === undefined) {
      const base = defaultValueName(summary, field);
      name = base;
      // As Excel, number a default name that is taken.
      for (let n = 2; taken.has(name.toLowerCase()); n++) name = base + n;
      taken.add(name.toLowerCase());
    }
    return Object.freeze({
      field,
      function: summary,
      name,
      ...(numFmt !== undefined && { numFmt }),
    });
  });

  if (typeof input.ref !== 'string')
    throw new TypeError('Expected the first cell of a pivot table');
  const ref = Range.parse(input.ref);
  if (ref.count !== 1) throw new RangeError('Expected one cell for a pivot table');
  if (ref.top < filters.length + (filters.length ? 2 : 1))
    throw new RangeError('There is no room for the filters above the pivot table');

  const pivot: NewPivotTable = {
    name: input.name == null ? fallbackName() : text(input.name, 'a pivot table name'),
    ref: ref.tl,
    source: checkedSource(input.source),
    rows,
    columns,
    filters,
    values: Object.freeze(named),
    layout: choice(input.layout, ['compact', 'outline', 'tabular'], 'compact'),
    style: checkedStyle(input.style),
    rowGrandTotals: flag(input.rowGrandTotals),
    columnGrandTotals: flag(input.columnGrandTotals),
  };
  return heldRecord(pivot, 'ref', 'source');
}

/** Where the body starts, as the location record of the file states it. */
export function pivotLayout({ rows, columns, values, filters, layout }: NewPivotTable) {
  const columnFields = columns.length + Number(values.length > 1);
  const filtersOnly = !rows.length && !columns.length && !values.length && filters.length > 0;
  return {
    firstHeaderRow: filtersOnly ? 0 : 1,
    firstDataRow: filtersOnly ? 0 : 1 + columnFields,
    firstDataCol:
      !rows.length && !columns.length ? 0 : layout === 'compact' ? 1 : Math.max(rows.length, 1),
  };
}

// The cells that a pivot table covers whatever its data is.
function knownBody(pivot: NewPivotTable): Range {
  const { top, left } = Range.parse(pivot.ref);
  const { firstDataRow, firstDataCol } = pivotLayout(pivot);
  const filtersOnly = firstDataRow === 0;
  return new Range(
    top,
    left,
    top + (filtersOnly ? 0 : firstDataRow),
    left + (filtersOnly ? 0 : firstDataCol + Math.max(pivot.values.length, 1) - 1),
  );
}
function knownCells(pivot: NewPivotTable): Range[] {
  const body = knownBody(pivot);
  const { top, left } = body;
  const count = pivot.filters.length;
  return count ? [new Range(top - count - 1, left, top - 2, left + 1), body] : [body];
}

/** The body of a pivot table after an edit, or undefined without any of its cells. Its layout
 * decides its size. The filters in the rows above belong to it. */
export function movedBody(body: Range, above: number, lines: GridSplice): Range | undefined {
  const { top, left, bottom, right } = body;
  // A filter has a name and a value.
  const width = Math.max(right, above && Math.min(left + 1, MAX_COLUMNS));
  const all = new Range(Math.max(1, top - above), left, bottom, width);
  const next = moveBlock(all, lines);
  if (!next || next === all) return next && body;
  const [down, across] = [next.top - all.top, next.left - all.left];
  return new Range(top + down, left + across, bottom + down, right + across);
}
/** The source after an edit. Without any cell left it keeps its range, as a cache needs one. */
export function movedSource(source: PivotSource, moves: ReferenceMoves, rows = 1): PivotSource {
  if (typeof source !== 'string') return source;
  const { sheet, range } = sourceRange(source);
  const next = moves.isEdited(sheet) ? moveRange(range, moves.lines) : range;
  if (!next || next === range || next.bottom - next.top + 1 < rows) return source;
  return rangeSource(sheet, next);
}
/** Stage a new pivot table. The result says whether it has any cells left, and is undefined
 * if nothing changes. */
export function stagePivotTable(
  pivot: NewPivotTable,
  moves: ReferenceMoves,
  own: boolean,
): (() => boolean) | undefined {
  const count = pivot.filters.length;
  const ref = own ? movedBody(knownBody(pivot), count && count + 1, moves.lines)?.tl : pivot.ref;
  // It needs a header row and a data row.
  const source = movedSource(pivot.source, moves, 2);
  if (ref === pivot.ref && source === pivot.source) return undefined;
  return () => {
    if (ref !== undefined) renew(pivot, { ref, source });
    return ref !== undefined;
  };
}

const descriptors = new WeakMap<KeptPart, LoadedPivotTable>();
const firstCell = (area: string) => area.split(':')[0]!;

/** The pivot tables of a loaded file, each with the part that holds it. */
export function loadedPivotTables(
  preserved: PreservedContent | undefined,
): [LoadedPivotTable, KeptPart][] {
  return (preserved?.pivotTables ?? []).flatMap((part) => {
    if (!part.pivot) return [];
    let known = descriptors.get(part);
    if (!known) {
      const { area, ...data } = part.pivot;
      const loaded: LoadedPivotTable = { ...data, ref: firstCell(area), loaded: true };
      descriptors.set(part, (known = heldRecord(loaded, 'ref', 'source')));
    }
    return [[known, part]];
  });
}
/** Keep the object that callers hold after an edit replaced the part. */
export function followPivotTable(before: KeptPart, after: KeptPart): void {
  const known = descriptors.get(before);
  if (!known || !after.pivot || before === after) return;
  const { area, source } = after.pivot;
  descriptors.delete(before);
  descriptors.set(after, known);
  renew(known, { ref: firstCell(area), ...(source !== undefined && { source }) });
}

/** Refuse a place that would make Excel repair the file or lose cells. */
export function checkPivotPlace(
  sheet: Worksheet,
  pivot: NewPivotTable,
  others: readonly NewPivotTable[],
): void {
  const cells = knownCells(pivot);
  const source =
    typeof pivot.source === 'string' ? sourceRange(pivot.source) : { sheet: '', range: undefined };
  const taken = [
    ...sheet.mergedRanges.filter((range) => range.count > 1),
    ...sheet.getTables().map((table) => table.range),
    ...others.flatMap(knownCells),
    ...(sheet.preserved?.pivotTables ?? []).flatMap((part) =>
      part.pivot ? [Range.parseCorners(part.pivot.area)] : [],
    ),
    ...(source.range && source.sheet.toLowerCase() === sheet.name.toLowerCase()
      ? [source.range]
      : []),
  ];
  const hit = taken.find((range) => cells.some((own) => own.intersects(range)));
  if (hit)
    throw new RangeError(
      `Pivot table ${pivot.name} overlaps ${columnLabel(hit.left)}${hit.top} on ${sheet.name}`,
    );
  if (cells.some((range) => range.bottom > MAX_ROWS || range.right > MAX_COLUMNS))
    throw new RangeError('The pivot table does not fit the sheet');
}

/** A new pivot table for a sheet, with a name that no other one of the workbook has. */
export function newPivotTable(
  sheet: Worksheet,
  options: unknown,
  own: readonly NewPivotTable[],
): NewPivotTable {
  const names = new Set(
    sheet.workbook.registeredWorksheets.flatMap((other) =>
      other.getPivotTables().map(({ name }) => name.toLowerCase()),
    ),
  );
  const pivot = checkedPivotTable(options, () => {
    let n = 1;
    while (names.has(`pivottable${n}`)) n++;
    return `PivotTable${n}`;
  });
  if (names.has(pivot.name.toLowerCase()))
    throw new RangeError(`The workbook already has a pivot table ${pivot.name}`);
  checkPivotPlace(sheet, pivot, own);
  return pivot;
}

/** The pivot tables of a model. Excel needs distinct names only within a sheet. */
export function restorePivotTables(sheet: Worksheet, input: unknown): NewPivotTable[] {
  if (input === undefined || input === null) return [];
  if (!Array.isArray(input)) throw new TypeError('Expected an array of pivot tables');
  const names = new Set<string>();
  const result: NewPivotTable[] = [];
  for (const item of input) {
    const pivot = checkedPivotTable(item, () => {
      throw new TypeError('A pivot table of a model needs a name');
    });
    if (names.has(pivot.name.toLowerCase())) throw new RangeError('Duplicate pivot table name');
    names.add(pivot.name.toLowerCase());
    checkPivotPlace(sheet, pivot, result);
    result.push(pivot);
  }
  return result;
}
