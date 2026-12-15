import { columnLabel, columnNumber, MAX_COLUMNS, MAX_ROWS } from './address.js';

const identifier = /[\p{L}\p{N}_.\\]/u;

/** Shift relative A1 coordinates, leaving strings, sheet names and structured references intact. */
export function translateFormula(formula: string, rowDelta: number, colDelta: number): string {
  const reference = /(\$?)([a-zA-Z]{1,3})(\$?)([1-9]\d{0,6})/y;
  let out = '';
  let start = 0;
  for (let i = 0; i < formula.length;) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      i++;
      while (i < formula.length) {
        if (formula[i++] !== ch) continue;
        if (formula[i] !== ch) break;
        i++;
      }
      continue;
    }
    if (ch === '[') {
      i++;
      let depth = 1;
      while (i < formula.length && depth) {
        if (formula[i] === '[') depth++;
        if (formula[i] === ']') depth--;
        i++;
      }
      continue;
    }
    reference.lastIndex = i;
    const token = reference.exec(formula);
    if (!token || identifier.test(formula[i - 1] ?? '')) {
      i++;
      continue;
    }
    const end = reference.lastIndex;
    const next = formula[end] ?? '';
    if (identifier.test(next) || next === '(' || next === '!' || next === '[') {
      i = end;
      continue;
    }
    const [, fixedCol, letters, fixedRow, digits] = token;
    let row = Number(digits);
    let col: number;
    try {
      col = columnNumber(letters!);
    } catch {
      // Out-of-grid tokens can be defined names.
      i = end;
      continue;
    }
    if (row > MAX_ROWS) {
      i = end;
      continue;
    }
    if (!fixedCol) col += colDelta;
    if (!fixedRow) row += rowDelta;
    out += formula.slice(start, i);
    out +=
      col < 1 || col > MAX_COLUMNS || row < 1 || row > MAX_ROWS
        ? '#REF!'
        : `${fixedCol}${columnLabel(col)}${fixedRow}${row}`;
    i = start = end;
  }
  return out + formula.slice(start);
}
