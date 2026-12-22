import type { Worksheet } from './worksheet.js';
import { checkText } from './value.js';
import { columnLabel, checkRow } from './address.js';
import { Range } from './range.js';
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
  return Range.parse(ref).shortRange;
}

export interface FilterValues {
  blank?: boolean;
  values: string[];
}

function checkFilterValues(filters: FilterValues): void {
  if (!Array.isArray(filters.values)) throw new TypeError('Expected a filter value list');
  if (filters.blank !== undefined && typeof filters.blank !== 'boolean')
    throw new TypeError('Invalid blank filter flag');
  for (const value of filters.values) checkText(value);
}

export function copyFilterValues(filters: FilterValues): FilterValues {
  const { blank, values } = filters;
  if (!Array.isArray(values)) throw new TypeError('Expected a filter value list');
  const snapshot = { values: Array.from(values), ...(blank !== undefined && { blank }) };
  checkFilterValues(snapshot);
  return snapshot;
}

export interface FilterColumn {
  colId: number;
  hiddenButton?: boolean;
  showButton?: boolean;
  filters?: FilterValues;
}

export interface AutoFilterCriteria {
  ref: string;
  filterMode?: boolean;
  columns: FilterColumn[];
}

// autoFilter remains an ExcelJS range. Only sheets imported with criteria
// need a separate record. The reader and model loader own detached data.
const criteria = new WeakMap<Worksheet, AutoFilterCriteria>();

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
  for (const { colId, hiddenButton, showButton, filters } of columns) {
    if (!Number.isInteger(colId) || colId < 0 || colId >= width || seen.has(colId))
      throw new RangeError('Invalid filter column index');
    seen.add(colId);
    for (const flag of [hiddenButton, showButton])
      if (flag !== undefined && typeof flag !== 'boolean')
        throw new TypeError('Invalid filter flag');
    if (filters !== undefined) checkFilterValues(filters);
  }
  criteria.set(sheet, input);
}
