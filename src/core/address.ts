export const MAX_ROWS = 1_048_576;
export const MAX_COLUMNS = 16_384;

export function checkRow(row: number): void {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS) {
    throw new RangeError(`Row must be an integer from 1 to ${MAX_ROWS}`);
  }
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
  const match = /^\$?([a-zA-Z]{1,3})\$?([1-9][0-9]{0,6})$/.exec(address);
  if (!match) throw new RangeError('Expected a single A1 cell address');
  const row = Number(match[2]);
  checkRow(row);
  return { row, col: columnNumber(match[1]!) };
}

export interface Address {
  sheetName?: string | undefined;
  address: string;
  col: string | number;
  row: string | number;
  $col$row: string;
}
