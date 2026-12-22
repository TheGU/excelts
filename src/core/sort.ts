import { Range } from './range.js';
import { checkText } from './value.js';

export const maxSortKeys = 64;

interface SortCondition {
  ref: string;
  descending?: boolean;
  sortBy?: 'value';
  customList?: string;
}

export interface SortState {
  ref: string;
  columnSort?: boolean;
  caseSensitive?: boolean;
  sortMethod?: 'stroke' | 'pinYin' | 'none';
  conditions: SortCondition[];
}

export function sortMethod(value: string): NonNullable<SortState['sortMethod']> {
  if (value === 'stroke' || value === 'pinYin' || value === 'none') return value;
  throw new RangeError('Invalid sort method');
}

function containedRange(ref: string, parent: Range): Range {
  const range = Range.parse(ref);
  if (!parent.contains(range.top, range.left) || !parent.contains(range.bottom, range.right))
    throw new RangeError('Sort range outside its parent');
  return range;
}

function checkFlag(value: boolean | undefined): void {
  if (value !== undefined && typeof value !== 'boolean') throw new TypeError('Invalid sort flag');
}

// Sort records describe the saved ordering. Never reorder worksheet rows on import.
export function copySortState(input: SortState, filter: Range): SortState {
  const { ref, columnSort, caseSensitive, sortMethod: method, conditions } = input;
  const range = containedRange(ref, filter);
  checkFlag(columnSort);
  checkFlag(caseSensitive);
  if (!Array.isArray(conditions) || !conditions.length || conditions.length > maxSortKeys)
    throw new RangeError('Expected one to 64 sort keys');
  const keys = Array.from(conditions, ({ ref, descending, sortBy, customList }): SortCondition => {
    const key = containedRange(ref, range);
    if (columnSort ? key.top !== key.bottom : key.left !== key.right)
      throw new RangeError('Expected a single sort row or column');
    checkFlag(descending);
    const result: SortCondition = { ref: key.shortRange };
    if (descending !== undefined) result.descending = descending;
    if (sortBy !== undefined) {
      if (sortBy !== 'value') throw new RangeError('Invalid sort type');
      result.sortBy = sortBy;
    }
    if (customList !== undefined) {
      checkText(customList);
      result.customList = customList;
    }
    return result;
  });
  const result: SortState = { ref: range.shortRange, conditions: keys };
  if (columnSort !== undefined) result.columnSort = columnSort;
  if (caseSensitive !== undefined) result.caseSensitive = caseSensitive;
  if (method !== undefined) result.sortMethod = sortMethod(method);
  return result;
}
