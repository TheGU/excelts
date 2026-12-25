import { Range } from './range.js';
import type { TableProperties } from './table.js';
import type { Worksheet } from './worksheet.js';

// ExcelJS's XLSX reader stores the table rectangle and leaves its rows in the grid.
export type GridTable = Omit<TableProperties, 'ref' | 'rows'> & {
  tableRef: string;
  ref?: never;
  rows?: never;
  /** The single data row is Excel's blank insert row. */
  insertRow?: boolean;
};

export const defaultTableCellLimit = 250_000;

export function tableBounds(table: GridTable): Range {
  const { headerRow = true, totalsRow = false } = table;
  if (typeof headerRow !== 'boolean' || typeof totalsRow !== 'boolean')
    throw new TypeError('Invalid table row flag');
  const range = Range.parse(table.tableRef);
  // There must be a header or at least one body row above the totals.
  if (
    !Array.isArray(table.columns) ||
    range.right - range.left + 1 !== table.columns.length ||
    range.bottom - range.top + 1 <= Number(totalsRow)
  )
    throw new RangeError('Invalid table dimensions');
  return range;
}

// Build the editable draft from the already staged cells without rewriting them.
// Callers charge the area of each range before expanding it.
export function tableFromGrid(
  sheet: Worksheet,
  table: GridTable,
  range: Range,
  checkpoint?: () => void,
): TableProperties {
  const { headerRow = true, totalsRow = false } = table;
  const rows = [];
  for (let r = range.top + Number(headerRow); r <= range.bottom - Number(totalsRow); r++) {
    if (r % 256 === 0) checkpoint?.();
    rows.push(table.columns.map((_, i) => sheet.findCell(r, range.left + i)?.value ?? null));
  }
  const columns = totalsRow
    ? table.columns.map((input, i) => {
        const column = { ...input };
        const cell = sheet.findCell(range.bottom, range.left + i);
        if (column.totalsRowFunction === 'custom' && !column.totalsRowFormula && cell?.formula)
          column.totalsRowFormula = cell.formula;
        const result = cell?.result;
        if (result !== undefined) column.totalsRowResult = result;
        return column;
      })
    : table.columns;
  const blank = table.insertRow && rows.length === 1 && rows[0]!.every((value) => value === null);
  return { ...table, ref: range.tl, columns, rows: blank ? [] : rows };
}
