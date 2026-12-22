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
