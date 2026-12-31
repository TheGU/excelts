import { readFont } from '../font.js';
import { supported } from '../style-fields.js';
import { MAX_COLUMNS, MAX_ROWS } from '../../core/address.js';
import { Range } from '../../core/range.js';
import { translateFormula } from '../../core/translate.js';
import { fromSerial } from '../date.js';
import {
  richValue,
  checkedError,
  type CellFormulaValue,
  type CellSharedFormulaValue,
  type StoredCellValue,
  type FormulaResult,
  type CellRichTextValue,
  type RichText,
} from '../../core/value.js';
import { child, children, type XmlNode } from './node.js';
import { type Budget, invalid, optional, XlsxReadError } from './budget.js';

import { decodeText } from '../xml.js';
export { decodeText };
export type SharedString = string | CellRichTextValue;

// Excel and the model have no cell with more text. No read option can raise this.
function checkLength(length: number, limit = 32_767, kind = 'Cell text'): void {
  if (length > limit)
    throw new XlsxReadError(
      'LIMIT',
      undefined,
      `${kind} exceeds ${limit.toLocaleString('en')} characters`,
    );
}

function readRun(run: XmlNode): RichText {
  const text = decodeText(child(run, 't')?.text ?? '');
  const props = child(run, 'rPr');
  const font = props && supported('font', readFont(props, true));
  return font ? { text, font } : { text };
}

// Pronunciation guides and extensions can follow the displayed text. Their
// nested t elements are annotations, never part of the string or its runs.
export function readString(node: XmlNode, inCell = false): SharedString {
  const runs = children(node, 'r').map(readRun);
  const text = decodeText(child(node, 't')?.text ?? '');
  // The schema allows plain text ahead of the runs. It is part of the value.
  if (runs.length && text) runs.unshift({ text });
  if (inCell)
    checkLength(runs.length ? runs.reduce((sum, run) => sum + run.text.length, 0) : text.length);
  return runs.length ? richValue(runs) : text;
}

function plainText(label: SharedString): string {
  return typeof label === 'string' ? label : label.richText.map(({ text }) => text).join('');
}

// ExcelJS writes NaN and infinities, which Excel cannot hold.
function numberValue(text: string): number | null {
  if (!/^\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\s*$/.test(text)) return null;
  const number = Number(text);
  return Number.isFinite(number) ? number : null;
}

function rawValue(
  node: XmlNode,
  type: string | undefined,
  strings: readonly SharedString[],
  date1904: boolean,
  isDate: boolean,
  strict: boolean,
  onlyValue?: XmlNode,
): FormulaResult | CellRichTextValue | null {
  const value = onlyValue ?? child(node, 'v');
  const inline = onlyValue ? undefined : child(node, 'is');
  let text = value?.text ?? '';
  // ExcelJS streams a rich label with zero runs as <is/>. Its document
  // reader treats the cell as blank. A lone empty run still has a child.
  const blank = inline && !inline.children.length && !inline.text.trim();
  if (blank && !value) return null;
  // ExcelJS finds the text of a cell in either element, whatever its type.
  if (inline && !blank && (type === 'inlineStr' || !value)) {
    const label = readString(inline, true);
    if (type === 'inlineStr' || type === 'str') return label;
    text = plainText(label);
  }
  // Several producers write an empty value for a blank cell.
  if (!text && (type !== 'str' || (child(node, 'f') && !value))) return null;
  if (type === 'd') {
    // Excel writes an elapsed time as a duration, although the schema has none.
    const [duration, ...units] =
      /^PT(?=\d)(?:(\d{1,9})H)?(?:(\d{1,9})M)?(?:(\d{1,9}(?:\.\d+)?)S)?$/.exec(text) ?? [];
    if (duration) {
      const [hours = 0, minutes = 0, seconds = 0] = units.map((unit) => Number(unit ?? 0));
      return fromSerial((hours * 3600 + minutes * 60 + seconds) / 86_400, date1904);
    }
    // A time of day has the date that Excel stores with it, day zero.
    if (/^\d{2}:/.test(text)) text = `${date1904 ? '1904-01-01' : '1899-12-30'}T${text}`;
    if (!/^\d{4}-\d{2}-\d{2}(?:T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?)?$/.test(text))
      invalid();
    const day = new Date(text.slice(0, 10));
    if (!Number.isFinite(day.getTime()) || day.toISOString().slice(0, 10) !== text.slice(0, 10))
      invalid();
    const date = new Date(
      text.includes('T') && !/(Z|[+-]\d{2}:\d{2})$/.test(text) ? text + 'Z' : text,
    );
    if (!Number.isFinite(date.getTime())) invalid();
    return date;
  }
  if (type === 's') {
    if (!/^\d+$/.test(text)) invalid();
    const index = Number(text);
    if (!Number.isSafeInteger(index) || !Object.hasOwn(strings, index)) invalid();
    // Direct readers can receive a caller-owned cache. Look up only this
    // index, once, and never reinterpret a non-string entry as a formula.
    const label = strings[index];
    if (typeof label === 'string') return label;
    if (!label || typeof label !== 'object' || !Array.isArray(label.richText)) invalid();
    return label;
  }
  // ExcelJS writes any caller text as an error. Without a hash it is no code.
  if (type === 'str' || type === 'inlineStr' || (type === 'e' && !text.startsWith('#'))) {
    const label = decodeText(text);
    checkLength(label.length);
    return label;
  }
  if (type === 'b') {
    if (text === '0' || text === 'false') return false;
    if (text === '1' || text === 'true') return true;
    return invalid();
  }
  if (type === 'e') {
    checkLength(text.length);
    return checkedError(text);
  }
  const number = numberValue(text);
  if (type && type !== 'n' && (strict || number === null)) invalid('UNSUPPORTED');
  if (number === null) return strict ? invalid() : null;
  return isDate ? fromSerial(number, date1904) : number;
}

type Position = { row: number; col: number };

// ExcelJS 4.4.0 moves a formula without the range of its group. Keep the size
// of the range and start it at the formula again.
export function groupRange(ref: string | undefined, { row, col }: Position): Range {
  const { top, left, bottom, right } =
    (ref && optional(() => Range.parseCorners(ref))) || new Range(row, col, row, col);
  return new Range(
    row,
    col,
    Math.min(row + bottom - top, MAX_ROWS),
    Math.min(col + right - left, MAX_COLUMNS),
  );
}

export interface SharedMaster {
  readonly formula: string;
  range: Range;
  /** Its cell holds something else. Followers cannot link to it. */
  replaced?: boolean;
}

/** Resolve the shared formulas of one sheet in document order. A range is only
 * a hint. A reader that keeps its master can extend the range to a later
 * follower. Otherwise a follower outside it gets its own expression, which any
 * writer can represent. Without an earlier master there is no formula. A link
 * names the address of its master, so only the first group at an address has links. */
export function sharedFormulas(
  budget: Budget,
  addresses = new Map<string, SharedMaster>(),
  extend?: (range: Range) => void,
) {
  const masters = new Map<string, SharedMaster>();
  return (
    formula: string,
    { si = '', ref }: { si?: string | undefined; ref?: string | undefined },
    cell: Position,
  ): CellFormulaValue | CellSharedFormulaValue | undefined => {
    const master = masters.get(si);
    if (formula) {
      if (!ref && master) return { formula };
      const range = groupRange(ref, cell);
      const replaced = addresses.has(range.tl);
      const next = { formula, range, replaced };
      masters.set(si, next);
      if (!replaced) addresses.set(range.tl, next);
      return ref && !replaced ? { formula, shareType: 'shared', ref: range.range } : { formula };
    }
    if (!master) return undefined;
    let { range } = master;
    if (master.replaced) return { formula: ownFormula(master, cell, budget) };
    if (extend && !range.containsEx(cell) && cell.row >= range.top && cell.col >= range.left) {
      const { top, left, bottom, right } = range;
      range = new Range(top, left, Math.max(bottom, cell.row), Math.max(right, cell.col));
      master.range = range;
      extend(range);
    }
    if (range.containsEx(cell)) return { sharedFormula: range.tl };
    return { formula: ownFormula(master, cell, budget) };
  };
}

/** The expression that a follower has without its link. */
export function ownFormula({ formula, range }: SharedMaster, cell: Position, budget: Budget) {
  const own = translateFormula(formula, cell.row - range.top, cell.col - range.left);
  budget.take('maxText', own.length);
  return own;
}

/** The expression without the equals sign that ExcelJS writes when a caller supplies one. */
export function expression(text: string): string {
  const formula = text.replace(/^\s*=/, '');
  return formula.trim() && formula;
}

export function readValue(
  node: XmlNode,
  strings: readonly SharedString[],
  date1904: boolean,
  isDate: boolean,
  cell: Position,
  shared: ReturnType<typeof sharedFormulas>,
  // Refuse what the model would lose, for content on its way to a file.
  strict = false,
): StoredCellValue {
  if (node.name !== 'c') invalid();
  const only = node.children.length === 1 ? node.children[0] : undefined;
  if (only?.name === 'v' && only.uri === node.uri)
    return rawValue(node, node.attrs.t, strings, date1904, isDate, strict, only);
  const record = child(node, 'f');
  const tags = new Set<string>();
  for (const item of node.children) {
    if (item.uri !== node.uri || !['v', 'f', 'is'].includes(item.name)) continue;
    if (tags.has(item.name)) invalid();
    tags.add(item.name);
  }
  if (strict && tags.has('is') && (node.attrs.t !== 'inlineStr' || tags.size > 1)) invalid();
  const result = rawValue(node, node.attrs.t, strings, date1904, isDate, strict);
  if (!record) return result;
  const rich = result && typeof result === 'object' && 'richText' in result;
  if (strict && rich) invalid('UNSUPPORTED');
  if (record.children.length) invalid();
  const { t = 'normal', si, ref } = record.attrs;
  // The inputs of a what-if table have no model. Keep the value it computed.
  if (t === 'dataTable') return result;
  if (strict && !['normal', 'array', 'shared'].includes(t)) invalid('UNSUPPORTED');
  const formula = expression(decodeText(record.text));
  let value: CellFormulaValue | CellSharedFormulaValue | undefined;
  if (t === 'shared') value = shared(formula, { si, ref }, cell);
  else if (formula)
    value =
      t === 'array'
        ? { formula, shareType: t, ref: groupRange(ref, cell).shortRange }
        : { formula };
  if (!value) return strict ? invalid() : result;
  checkLength(value.formula?.length ?? 0, 8192, 'Formula');
  // A formula has no rich result. Its text is what a spreadsheet program shows.
  return result === null ? value : { ...value, result: rich ? plainText(result) : result };
}
