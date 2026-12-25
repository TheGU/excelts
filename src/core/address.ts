export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

export function checkRow(row: number): void {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) {
    throw new RangeError(`Row must be an integer from 1 to ${MAX_ROWS}`);
  }
}

/** Replace canonical decimal text, as in getCell('2', '2'). Leave other input
 * to the check of the caller. */
export function decimalIndex<T>(value: T): T | number {
  return typeof value === 'string' && /^[1-9][0-9]{0,6}$/.test(value) ? Number(value) : value;
}

export function rowNumber(row: number | string): number {
  const number = decimalIndex(row) as number;
  checkRow(number);
  return number;
}

export function checkColumn(column: number): void {
  if (!Number.isInteger(column) || column < 1 || column > MAX_COLUMNS) {
    throw new RangeError(`Column must be an integer from 1 to ${MAX_COLUMNS}`);
  }
}

export function columnNumber(label: string): number {
  if (!/^[a-zA-Z]{1,3}$/.test(label)) throw new RangeError('Invalid column label');
  let column = 0;
  for (const letter of label.toUpperCase()) {
    column = column * 26 + letter.charCodeAt(0) - 64;
  }
  checkColumn(column);
  return column;
}

export function columnLabel(column: number): string {
  checkColumn(column);
  let label = '';
  while (column > 0) {
    column--;
    label = String.fromCharCode(65 + (column % 26)) + label;
    column = Math.floor(column / 26);
  }
  return label;
}

export function parseAddress(address: string): { row: number; col: number } {
  // ExcelJS skips outer blanks, as left by 'A1, B1'.split(',').
  const text = typeof address === 'string' ? address.trim() : address;
  const match = /^\$?([a-zA-Z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(text);
  if (!match) throw new RangeError('Expected a single A1 cell address');
  const row = Number(match[2]);
  checkRow(row);
  return { row, col: columnNumber(match[1]!) };
}

// Only callers that support entire rows or columns should opt into this
// grammar. Ordinary cell addresses still need a letter and a row number.
export function axisBounds(text: string) {
  const rowMatch = /^\$?([1-9]\d{0,6}):\$?([1-9]\d{0,6})$/.exec(text);
  const match = rowMatch ?? /^\$?([a-z]{1,3}):\$?([a-z]{1,3})$/i.exec(text);
  if (!match) return undefined;
  const rows = rowMatch !== null;
  const start = rows ? Number(match[1]) : columnNumber(match[1]!);
  const end = rows ? Number(match[2]) : columnNumber(match[2]!);
  if (rows) {
    checkRow(start);
    checkRow(end);
  }
  if (start > end) throw new RangeError('Reversed row or column range');
  return { rows, start, end };
}

export interface Address {
  sheetName?: string | undefined;
  address: string;
  col: string | number;
  row: string | number;
  $col$row: string;
}

export type RowLookup = Pick<Address, 'row'> & Partial<Address>;
export type QualifiedPoint = RowLookup & { sheetName: string; col: Address['col'] };

export function addressCoordinates(point: RowLookup, rowOnly = false) {
  const row = coordinate(point.row);
  checkRow(row);
  // Use the first column solely to resolve the owner of a row-only lookup.
  if (rowOnly && !('col' in point) && !('address' in point) && !('$col$row' in point))
    return { row, col: 1, expected: 'A' };
  const col = coordinate(point.col);
  const expected = columnLabel(col);
  if (
    ('address' in point && point.address !== expected + row) ||
    ('$col$row' in point && point.$col$row !== '$' + expected + '$' + row)
  )
    throw new RangeError('Mismatched matrix address');
  return { row, col, expected };
}

// Address declares strings in ExcelJS. Only canonical decimal indices refer
// to actual array slots. Validate before reading or writing the array.
function coordinate(value: number | string | undefined): number {
  const index = decimalIndex(value);
  if (typeof index !== 'number') throw new RangeError('Invalid matrix coordinate');
  return index;
}
