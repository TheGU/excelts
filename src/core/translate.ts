import { columnLabel, columnNumber, MAX_COLUMNS, MAX_ROWS } from './address.js';

const identifier = /[\p{L}\p{N}\p{M}_.\\]/u;

// Offsets from the sticky token matchers count UTF-16 code units. A name
// immediately before a token may end with the second half of a surrogate pair.
function inName(text: string, offset: number): boolean {
  const unit = text.charCodeAt(offset);
  if (unit >= 0xdc00 && unit <= 0xdfff) offset--;
  const point = text.codePointAt(offset);
  return point !== undefined && identifier.test(String.fromCodePoint(point));
}

// A whole-axis reference has two endpoints of the same kind. Preserve
// out-of-grid names as written, and report a shift past a grid edge as #REF!.
function shiftAxis(text: string, columns: boolean, delta: number): string | undefined {
  const fixed = text.startsWith('$');
  const label = fixed ? text.slice(1) : text;
  const max = columns ? MAX_COLUMNS : MAX_ROWS;
  let position: number;
  if (columns) {
    try {
      position = columnNumber(label);
    } catch {
      return;
    }
  } else position = Number(label);
  if (position > max) return;
  if (!fixed) position += delta;
  if (position < 1 || position > max) return '#REF!';
  return (fixed ? '$' : '') + (columns ? columnLabel(position) : String(position));
}

/** Shift relative A1 coordinates, leaving strings, sheet names and structured references intact.
 * A sort in Excel also leaves every reference with a sheet name as it is. */
export function translateFormula(
  formula: string,
  rowDelta: number,
  colDelta: number,
  keepSheetReferences = false,
): string {
  const reference = /(\$?)([a-zA-Z]{1,3})(\$?)([1-9]\d{0,6})/y;
  const columns = /(\$?[a-zA-Z]{1,3}):(\$?[a-zA-Z]{1,3})/y;
  const rows = /(\$?[1-9]\d{0,6}):(\$?[1-9]\d{0,6})/y;
  const sheetSpan = /[\p{L}\p{N}\p{M}_.\\]{1,31}:[\p{L}\p{N}\p{M}_.\\]{1,31}(?=!)/uy;
  const sheetReference =
    /!\$?(?:[a-z]{1,3}\$?\d{1,7}|[a-z]{1,3}|\d{1,7})(?::\$?(?:[a-z]{1,3}\$?\d{1,7}|[a-z]{1,3}|\d{1,7}))?/iy;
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
        // An apostrophe escapes a literal bracket or another apostrophe in
        // a structured reference. Neither character changes the nesting.
        if (formula[i] === "'" && ["'", '[', ']'].includes(formula[i + 1] ?? '')) {
          i += 2;
          continue;
        }
        if (formula[i] === '[') depth++;
        if (formula[i] === ']') depth--;
        i++;
      }
      continue;
    }
    if (ch === '!' && keepSheetReferences) {
      sheetReference.lastIndex = i;
      i = sheetReference.test(formula) ? sheetReference.lastIndex : i + 1;
      continue;
    }
    if (inName(formula, i - 1)) {
      i++;
      continue;
    }
    // An unquoted sheet span like A1:B2! can look exactly like a cell range.
    sheetSpan.lastIndex = i;
    if (sheetSpan.test(formula)) {
      i = sheetSpan.lastIndex;
      continue;
    }
    const axis = /[a-zA-Z]/.test(ch === '$' ? (formula[i + 1] ?? '') : ch) ? columns : rows;
    axis.lastIndex = i;
    const pair = axis.exec(formula);
    if (pair) {
      const next = formula[axis.lastIndex] ?? '';
      if (!inName(formula, axis.lastIndex) && !['(', '!', '['].includes(next)) {
        const delta = axis === columns ? colDelta : rowDelta;
        const first = shiftAxis(pair[1]!, axis === columns, delta);
        const last = shiftAxis(pair[2]!, axis === columns, delta);
        if (first !== undefined && last !== undefined) {
          out += formula.slice(start, i) + first + ':' + last;
          start = axis.lastIndex;
        }
        i = axis.lastIndex;
        continue;
      }
    }
    reference.lastIndex = i;
    const token = reference.exec(formula);
    if (!token) {
      i++;
      continue;
    }
    const end = reference.lastIndex;
    const next = formula[end] ?? '';
    if (inName(formula, end) || next === '(' || next === '!' || next === '[') {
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
