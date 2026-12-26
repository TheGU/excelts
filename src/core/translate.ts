import { MAX_COLUMNS, MAX_ROWS } from './address.js';
import { pointText, rewriteReferences, type ReferencePoint } from './references.js';

/** Shift relative A1 coordinates, leaving strings, sheet names and structured references intact.
 * A sort in Excel also leaves every reference with a sheet name as it is. */
export function translateFormula(
  formula: string,
  rowDelta: number,
  colDelta: number,
  keepSheetReferences = false,
): string {
  const shift = (point: ReferencePoint): string => {
    const col = point.col && !point.fixedCol ? point.col + colDelta : point.col;
    const row = point.row && !point.fixedRow ? point.row + rowDelta : point.row;
    const lost =
      (point.col > 0 && (col < 1 || col > MAX_COLUMNS)) ||
      (point.row > 0 && (row < 1 || row > MAX_ROWS));
    return lost ? '#REF!' : pointText(point, row, col);
  };
  return rewriteReferences(formula, ({ sheet, first, last }) => {
    if (keepSheetReferences && sheet !== undefined) return undefined;
    if (!last) return shift(first);
    return shift(first) + formula.slice(first.end, last.start) + shift(last);
  });
}
