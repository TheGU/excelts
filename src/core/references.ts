import { columnLabel, MAX_COLUMNS, MAX_ROWS } from './address.js';

/** One end of a reference. A whole row has column 0 and a whole column has row 0. */
export interface ReferencePoint {
  readonly col: number;
  readonly row: number;
  readonly fixedCol: boolean;
  readonly fixedRow: boolean;
  readonly start: number;
  readonly end: number;
}

/** A reference in A1 style with its position in the formula. */
export interface Reference {
  /** The text before the exclamation mark, such as a sheet, a 3D span or a sheet of
   * another workbook. Undefined if the reference has none. */
  readonly sheet: string | undefined;
  readonly kind: 'cell' | 'row' | 'column';
  readonly first: ReferencePoint;
  readonly last: ReferencePoint | undefined;
  readonly start: number;
  readonly end: number;
}

const enum Code {
  Mark = 33,
  Quote = 34,
  Hash = 35,
  Dollar = 36,
  Apostrophe = 39,
  Parenthesis = 40,
  Colon = 58,
  Open = 91,
  Close = 93,
}

const enum Kind {
  Other,
  Letter,
  Digit,
  /** Another character of a name. */
  Name,
}

const kinds = Uint8Array.from({ length: 128 }, (_, code) => {
  const text = String.fromCharCode(code);
  if (/[a-z]/i.test(text)) return Kind.Letter;
  if (/\d/.test(text)) return Kind.Digit;
  return /[_.\\]/.test(text) ? Kind.Name : Kind.Other;
});
/** ASCII characters that start neither a word nor quoted text, brackets, a sheet name or a reference. */
const operators = kinds.map((kind, code) =>
  kind || '!"#$\'['.includes(String.fromCharCode(code)) ? 0 : 1,
);
const unicodeName = /[\p{L}\p{N}\p{M}]/u;
const blank = /[ \t\r\n]/;

function kindAt(text: string, at: number): Kind {
  const code = text.charCodeAt(at);
  if (code < 128) return kinds[code]!;
  // The code is NaN at the end of the text.
  if (!(code >= 128)) return Kind.Other;
  return unicodeName.test(String.fromCodePoint(text.codePointAt(at)!)) ? Kind.Name : Kind.Other;
}

/** The end of the name, number or address that starts here. */
function wordEnd(text: string, at: number): number {
  for (;;) {
    while (at < text.length && kinds[text.charCodeAt(at)]) at++;
    if (!kindAt(text, at)) return at;
    at += text.codePointAt(at)! > 0xffff ? 2 : 1;
  }
}

function blankEnd(text: string, at: number): number {
  // Most references have an operator or the end of the text next to them.
  while (!(text.charCodeAt(at) > 32) && blank.test(text.charAt(at))) at++;
  return at;
}

function quoteEnd(text: string, at: number): number {
  const quote = text.charCodeAt(at++);
  while (at < text.length) {
    if (text.charCodeAt(at++) !== quote) continue;
    if (text.charCodeAt(at) !== quote) break;
    at++;
  }
  return at;
}

function bracketEnd(text: string, at: number): number {
  let depth = 1;
  for (at++; depth && at < text.length; at++) {
    const code = text.charCodeAt(at);
    if (code === Code.Open) depth++;
    else if (code === Code.Close) depth--;
    else if (code === Code.Apostrophe) {
      // An apostrophe escapes a literal bracket or another apostrophe in
      // a structured reference. Neither character changes the nesting.
      const next = text.charCodeAt(at + 1);
      if (next === Code.Apostrophe || next === Code.Open || next === Code.Close) at++;
    }
  }
  return at;
}

/** The end of the quoted text, brackets, word or single character that starts here. */
function tokenEnd(text: string, at: number): number {
  const code = text.charCodeAt(at);
  if (code === Code.Quote || code === Code.Apostrophe) return quoteEnd(text, at);
  if (code === Code.Open) return bracketEnd(text, at);
  return kindAt(text, at) ? wordEnd(text, at) : at + 1;
}

/** The exclamation mark after the sheet name that starts here, or -1. */
function sheetMark(text: string, at: number, next: number): number {
  const code = text.charCodeAt(at);
  if (code === Code.Mark) return at;
  let end = next;
  if (code !== Code.Apostrophe) {
    // The number of a workbook, or an error such as #REF! for a lost sheet.
    if (code === Code.Open || code === Code.Hash) end = wordEnd(text, next);
    else if (!kindAt(text, at)) return -1;
    // A sheet span like A1:B2! can look exactly like a cell range.
    if (text.charCodeAt(end) === Code.Colon) {
      const last = wordEnd(text, end + 1);
      if (last > end + 1 && text.charCodeAt(last) === Code.Mark) return last;
    }
  }
  return text.charCodeAt(end) === Code.Mark ? end : -1;
}

function pointAt(text: string, start: number): ReferencePoint | undefined {
  let at = start;
  let fixed = text.charCodeAt(at) === Code.Dollar;
  if (fixed) at++;
  let col = 0;
  for (let count = 0; kindAt(text, at) === Kind.Letter; at++) {
    if (++count > 3) return undefined;
    col = col * 26 + (text.charCodeAt(at) & 31);
  }
  const fixedCol = col > 0 && fixed;
  if (col) {
    fixed = text.charCodeAt(at) === Code.Dollar;
    if (fixed) at++;
  }
  let row = 0;
  for (let count = 0; kindAt(text, at) === Kind.Digit; at++) {
    row = row * 10 + text.charCodeAt(at) - 48;
    // A leading zero belongs to a name or a number.
    if (!row || ++count > 7) return undefined;
  }
  if (!row && (!col || fixed)) return undefined;
  // Tokens outside the grid can be defined names.
  if (row > MAX_ROWS || col > MAX_COLUMNS || kindAt(text, at)) return undefined;
  const next = text.charCodeAt(at);
  if (next === Code.Parenthesis || next === Code.Mark || next === Code.Open) return undefined;
  return { col, row, fixedCol, fixedRow: fixed, start, end: at };
}

function referenceAt(text: string, start: number, sheet: string | undefined) {
  const first = pointAt(text, start);
  if (!first) return undefined;
  const kind: Reference['kind'] = !first.col ? 'row' : !first.row ? 'column' : 'cell';
  // Only a range of cells can have blanks around its colon.
  const cell = kind === 'cell';
  const between = cell ? blankEnd(text, first.end) : first.end;
  if (text.charCodeAt(between) === Code.Colon) {
    const last = pointAt(text, cell ? blankEnd(text, between + 1) : between + 1);
    if (last && !last.col === !first.col && !last.row === !first.row)
      return { sheet, kind, first, last, start, end: last.end };
  }
  return cell ? { sheet, kind, first, last: undefined, start, end: first.end } : undefined;
}

/** Write one end of a reference at another position. */
export function pointText(
  { fixedCol, fixedRow }: ReferencePoint,
  row: number,
  col: number,
): string {
  return (
    (fixedCol ? '$' : '') + (col ? columnLabel(col) : '') + (fixedRow ? '$' : '') + (row || '')
  );
}

/** Visit the references of a formula in order. The callback returns the new text of
 * a reference, or undefined to keep it. Quoted text, names, functions, structured
 * references and sheet names stay as they are. A formula without a change is returned
 * as the same string. */
export function rewriteReferences(
  formula: string,
  change: (reference: Reference) => string | undefined,
): string {
  let out = '';
  let copied = 0;
  for (let at = 0; at < formula.length;) {
    if (operators[formula.charCodeAt(at)]) {
      at++;
      continue;
    }
    let next = tokenEnd(formula, at);
    const mark = sheetMark(formula, at, next);
    let sheet: string | undefined;
    if (mark >= 0) {
      sheet = formula.slice(at, mark);
      at = next = mark + 1;
    }
    const reference: Reference | undefined = referenceAt(formula, at, sheet);
    if (!reference) {
      at = next;
      continue;
    }
    const text = change(reference);
    if (text !== undefined) {
      out += formula.slice(copied, reference.start) + text;
      copied = reference.end;
    }
    at = reference.end;
  }
  return copied ? out + formula.slice(copied) : formula;
}
