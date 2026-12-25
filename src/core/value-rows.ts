import type { Cell } from './cell.js';
import { ValueType } from './enums.js';
import { defaultCellLimit } from './limits.js';
import { readLiveValue, readValue, type CellValue, type StoredCellValue } from './value.js';
import type { Worksheet } from './worksheet.js';

// Explicit links belong to individual cells. Rectangle followers are added in
// one pass, whether or not callers have already accessed their handles.
export function hasOwnValue(cell: Cell): boolean {
  return cell.type !== ValueType.Null && (cell.master === cell || !!cell.directMerge);
}

export function fillFollowers(
  values: CellValue[],
  first: number,
  last: number,
  value: StoredCellValue,
  read = readLiveValue,
) {
  for (let n = first; n <= last; n++) values[n] = read(value);
}

// Walk the union of allocated rows and merge spans in order. Include empty
// allocated rows in sheet snapshots. CSV can omit them or emit gaps separately.
export function* valueRows(
  sheet: Worksheet | undefined,
  mode: 'live' | 'snapshot',
  maxMergedCells = defaultCellLimit,
  checkMerge?: (value: StoredCellValue, repetitions: number) => void,
) {
  if (!Number.isSafeInteger(maxMergedCells) || maxMergedCells < 0)
    throw new RangeError('Invalid merged cell limit');
  if (!sheet) return;
  let positions = maxMergedCells;
  let followers = 0;
  const spans = sheet.mergedRanges
    .filter((range) => range.count > 1)
    .sort((a, b) => a.top - b.top)
    .map((range) => {
      followers += range.count - 1;
      if (followers > positions) throw new RangeError('Merged cell limit exceeded');
      const cell = sheet.findCell(range.top, range.left);
      const value = (mode === 'snapshot' ? cell?.valueSnapshot : cell?.value) ?? null;
      checkMerge?.(value, range.count - 1);
      return { range, value };
    });

  const rows = sheet.allocatedRows();
  const active = new Set<(typeof spans)[number]>();
  let r = 0,
    m = 0,
    number = 0;
  while (active.size || r < rows.length || m < spans.length) {
    number = active.size
      ? number + 1
      : Math.min(rows[r]?.number ?? Infinity, spans[m]?.range.top ?? Infinity);
    while (spans[m]?.range.top === number) active.add(spans[m++]!);
    const row = rows[r]?.number === number ? rows[r++] : undefined;
    const values = row?.ownValues(mode === 'snapshot') ?? [];
    let width = 0;
    for (const span of active) {
      const { range, value } = span;
      const first = number === range.top ? range.left + 1 : range.left;
      if (first <= range.right) {
        width = Math.max(width, range.right);
        if (width > positions) throw new RangeError('Merged cell limit exceeded');
        fillFollowers(
          values,
          first,
          range.right,
          value,
          mode === 'snapshot' ? readValue : readLiveValue,
        );
      }
      if (range.bottom === number) active.delete(span);
    }
    // Count leading gaps too, especially for tall merges in the last column.
    positions -= width;
    if (row || values.length) yield { number, values };
  }
}
