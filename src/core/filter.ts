import { copySortState, type SortState } from './sort.js';
import type { Worksheet } from './worksheet.js';
import { checkText } from './value.js';
import { columnLabel, checkRow } from './address.js';
import { Range } from './range.js';
import { moveArea, moveRange, moveSpan, type GridSplice } from './splice.js';
type Point = string | { row: number; column: number };
export type AutoFilter = string | { from: Point; to: Point };
function address(point: Point): string {
  if (typeof point === 'string') return point;
  const { row, column } = point;
  checkRow(row);
  return columnLabel(column) + row;
}
export function filterRange(input: AutoFilter): string {
  const ref = typeof input === 'string' ? input : address(input.from) + ':' + address(input.to);
  return Range.parseCorners(ref).shortRange;
}

/** The filter after an edit, in the form that the caller gave it. */
export function moveFilter(input: AutoFilter, lines: GridSplice): AutoFilter | undefined {
  const range = Range.parse(filterRange(input));
  const next = moveRange(range, lines);
  if (!next || next === range) return next && input;
  if (typeof input === 'string') return next.shortRange;
  const point = (form: Point, row: number, column: number): Point =>
    typeof form === 'string' ? columnLabel(column) + row : { row, column };
  return {
    from: point(input.from, next.top, next.left),
    to: point(input.to, next.bottom, next.right),
  };
}

const calendars = [
  'none',
  'gregorian',
  'gregorianUs',
  'japan',
  'taiwan',
  'korea',
  'hijri',
  'thai',
  'hebrew',
  'gregorianMeFrench',
  'gregorianArabic',
  'gregorianXlitEnglish',
  'gregorianXlitFrench',
  'saka',
] as const;
type Calendar = (typeof calendars)[number];

export function filterCalendar(value: string): Calendar {
  const calendar = calendars.find((name) => name === value);
  if (!calendar) throw new RangeError('Invalid filter calendar');
  return calendar;
}

// Grouping fields belong to the selected calendar and are independent of the
// workbook date system. A JavaScript Date would normalize or shift them.
export const dateUnits = ['year', 'month', 'day', 'hour', 'minute', 'second'] as const;
type DateUnit = (typeof dateUnits)[number];
const bounds: Record<DateUnit, [number, number]> = {
  year: [0, 65535],
  month: [1, 12],
  day: [1, 31],
  hour: [0, 23],
  minute: [0, 59],
  second: [0, 59],
};
export type DateGroup = { dateTimeGrouping: DateUnit; year: number } & Partial<
  Record<DateUnit, number>
>;

export function filterGrouping(value: string): DateUnit {
  const unit = dateUnits.find((name) => name === value);
  if (!unit) throw new RangeError('Invalid filter grouping');
  return unit;
}

function copyDateGroup(input: DateGroup): DateGroup {
  const dateTimeGrouping = filterGrouping(input.dateTimeGrouping);
  const group: DateGroup = { dateTimeGrouping, year: input.year };
  const last = dateUnits.indexOf(dateTimeGrouping);
  for (const [index, unit] of dateUnits.entries()) {
    const value = unit === 'year' ? group.year : input[unit];
    if (value === undefined && index > last) continue;
    const [min, max] = bounds[unit];
    if (value === undefined || !Number.isInteger(value) || value < min || value > max)
      throw new RangeError('Invalid filter ' + unit);
    group[unit] = value;
  }
  return group;
}

export interface FilterValues {
  blank?: boolean;
  values: string[];
  calendarType?: Calendar;
  dateGroups?: DateGroup[];
}

export function copyFilterValues(filters: FilterValues): FilterValues {
  const { blank, values, calendarType, dateGroups } = filters;
  if (!Array.isArray(values)) throw new TypeError('Expected a filter value list');
  if (blank !== undefined && typeof blank !== 'boolean')
    throw new TypeError('Invalid blank filter flag');
  const snapshot: FilterValues = { values: Array.from(values) };
  for (const value of snapshot.values) checkText(value);
  if (blank !== undefined) snapshot.blank = blank;
  if (calendarType !== undefined) snapshot.calendarType = filterCalendar(calendarType);
  if (dateGroups !== undefined) {
    if (!Array.isArray(dateGroups)) throw new TypeError('Expected filter date groups');
    if (dateGroups.length) snapshot.dateGroups = Array.from(dateGroups, copyDateGroup);
  }
  return snapshot;
}

const operators = [
  'equal',
  'notEqual',
  'lessThan',
  'lessThanOrEqual',
  'greaterThan',
  'greaterThanOrEqual',
] as const;
type FilterOperator = (typeof operators)[number];

export interface CustomFilters {
  and?: boolean;
  rules: { operator?: FilterOperator; value: string }[];
}

export function filterOperator(input: string): FilterOperator {
  const operator = operators.find((value) => value === input);
  if (!operator) throw new RangeError('Invalid filter comparison');
  return operator;
}

export function copyCustomFilters(filters: CustomFilters): CustomFilters {
  const { and, rules } = filters;
  if (and !== undefined && typeof and !== 'boolean')
    throw new TypeError('Invalid filter conjunction');
  if (!Array.isArray(rules) || rules.length < 1 || rules.length > 2)
    throw new RangeError('Expected one or two filter comparisons');
  const copy = Array.from(rules, ({ operator, value }) => {
    checkText(value);
    return operator === undefined ? { value } : { operator: filterOperator(operator), value };
  });
  return and === undefined ? { rules: copy } : { and, rules: copy };
}

export interface FilterColumn {
  colId: number;
  hiddenButton?: boolean;
  showButton?: boolean;
  filters?: FilterValues;
  customFilters?: CustomFilters;
}

export interface AutoFilterCriteria {
  ref: string;
  filterMode?: boolean;
  columns: FilterColumn[];
  sortState?: SortState;
}

// autoFilter remains an ExcelJS range. Only sheets imported with criteria
// need a separate record. The reader and model loader own detached data.
const criteria = new WeakMap<Worksheet, AutoFilterCriteria>();

/** The criteria after an edit. A deleted column takes its own along. */
export function moveFilterCriteria(
  input: AutoFilterCriteria,
  lines: GridSplice,
): AutoFilterCriteria | undefined {
  const { left } = Range.parse(input.ref);
  const ref = moveArea(input.ref, lines);
  if (ref === undefined) return undefined;
  const next = Range.parse(ref).left;
  const columns = input.columns.flatMap((column) => {
    if (lines.axis === 'row') return [column];
    const at = left + column.colId;
    const span = moveSpan(at, at, lines);
    return span ? [{ ...column, colId: span[0] - next }] : [];
  });
  const { sortState, filterMode, ...rest } = input;
  const order = sortState && moveArea(sortState.ref, lines);
  const conditions = sortState?.conditions.flatMap((condition) => {
    const key = moveArea(condition.ref, lines);
    return key === undefined ? [] : [{ ...condition, ref: key }];
  });
  return {
    ...rest,
    ref,
    columns,
    // Without its last criterion the filter hides nothing.
    ...(filterMode !== undefined && (columns.length || !input.columns.length) && { filterMode }),
    ...(sortState &&
      order !== undefined &&
      conditions?.length && { sortState: { ...sortState, ref: order, conditions } }),
  };
}

export function filterCriteria(sheet: Worksheet): AutoFilterCriteria | undefined {
  return criteria.get(sheet);
}

export function restoreFilterCriteria(
  sheet: Worksheet,
  input: AutoFilterCriteria | undefined,
): void {
  if (
    input === undefined ||
    typeof sheet.autoFilter !== 'string' ||
    input.ref !== sheet.autoFilter
  ) {
    criteria.delete(sheet);
    return;
  }
  const { ref, columns, filterMode } = input;
  if (filterMode !== undefined && typeof filterMode !== 'boolean')
    throw new TypeError('Invalid worksheet filter mode');
  const range = Range.parse(ref);
  const width = range.right - range.left + 1;
  if (!Array.isArray(columns) || columns.length > width)
    throw new RangeError('Invalid filter columns');
  const seen = new Set<number>();
  for (const column of columns) {
    const { colId, hiddenButton, showButton, filters, customFilters } = column;
    if (!Number.isInteger(colId) || colId < 0 || colId >= width || seen.has(colId))
      throw new RangeError('Invalid filter column index');
    seen.add(colId);
    for (const flag of [hiddenButton, showButton])
      if (flag !== undefined && typeof flag !== 'boolean')
        throw new TypeError('Invalid filter flag');
    if (filters !== undefined) column.filters = copyFilterValues(filters);
    if (customFilters !== undefined) {
      if (filters !== undefined) throw new RangeError('Conflicting filter criteria');
      column.customFilters = copyCustomFilters(customFilters);
    }
  }
  if (input.sortState !== undefined) input.sortState = copySortState(input.sortState, range);
  criteria.set(sheet, input);
}
