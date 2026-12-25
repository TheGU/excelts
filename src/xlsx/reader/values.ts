import { readFont } from '../font.js';
import { Range } from '../../core/range.js';
import { fromSerial } from '../date.js';
import {
  richValue,
  checkedError,
  type StoredCellValue,
  type FormulaResult,
  type CellRichTextValue,
  type RichText,
} from '../../core/value.js';
import { child, type XmlNode } from './node.js';
import { invalid } from './budget.js';

import { decodeText } from '../xml.js';
export { decodeText };
export type SharedString = string | CellRichTextValue;

function readRun(run: XmlNode): RichText {
  const content = child(run, 't');
  const props = child(run, 'rPr');
  if (!content || content.children.length || run.children.length !== (props ? 2 : 1)) invalid();
  const text = decodeText(content.text);
  if (!props) return { text };
  return { text, font: readFont(props, true) };
}

function unsigned(value: string | undefined): number {
  if (value === undefined || !/^\d+$/.test(value) || Number(value) > 0xffffffff) invalid();
  return Number(value);
}

// CT_Rst stores pronunciation guides after the displayed text. Their nested
// t elements are annotations, never part of the string or its rich runs.
function checkGuides(node: XmlNode, start: number, length: number): void {
  let previousEnd = 0;
  for (let i = start; i < node.children.length; i++) {
    const item = node.children[i]!;
    if (item.uri !== node.uri || item.text.trim()) invalid();
    if (item.name === 'phoneticPr') {
      if (i !== node.children.length - 1 || item.children.length) invalid();
      unsigned(item.attrs.fontId);
    } else if (item.name === 'rPh') {
      const text = child(item, 't');
      if (!text || text.children.length || item.children.length !== 1) invalid();
      const begin = unsigned(item.attrs.sb);
      const end = unsigned(item.attrs.eb);
      if (begin < previousEnd || begin >= end || end > length) invalid();
      previousEnd = end;
    } else invalid('UNSUPPORTED');
  }
}

export function readString(node: XmlNode): SharedString {
  if (node.name !== 'si' && node.name !== 'is' && node.name !== 'text') invalid();
  const first = node.children[0];
  if (!first || first.uri !== node.uri) invalid();
  if (first.name === 't') {
    if (first.children.length) invalid();
    const text = decodeText(first.text);
    checkGuides(node, 1, text.length);
    return text;
  }
  const runs: RichText[] = [];
  let length = 0;
  for (const item of node.children) {
    if (item.uri !== node.uri || item.name !== 'r') break;
    const run = readRun(item);
    runs.push(run);
    length += run.text.length;
  }
  if (!runs.length) invalid();
  checkGuides(node, runs.length, length);
  return richValue(runs);
}

function numberValue(text: string): number {
  if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(text)) invalid();
  const number = Number(text);
  if (!Number.isFinite(number)) invalid();
  return number;
}

function rawValue(
  node: XmlNode,
  type: string | undefined,
  strings: readonly SharedString[],
  date1904: boolean,
  isDate: boolean,
): FormulaResult | CellRichTextValue | null {
  const value = child(node, 'v');
  const text = value?.text ?? '';
  if (type && !['n', 'str', 's', 'inlineStr', 'b', 'd', 'e'].includes(type)) invalid('UNSUPPORTED');
  if (child(node, 'f') && (!value || (!text && type !== 'str'))) return null;
  if (type === 'd') {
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
  if (type === 'inlineStr') {
    const inline = child(node, 'is');
    // ExcelJS streams a rich label with zero runs as <is/>. Its document
    // reader treats the cell as blank. A lone empty run still has a child.
    if (inline && !inline.children.length && !inline.text.trim()) return null;
    return inline ? readString(inline) : '';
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
  if (type === 'str') return decodeText(text);
  if (type === 'b') {
    if (text === '0' || text === 'false') return false;
    if (text === '1' || text === 'true') return true;
    return invalid();
  }
  if (type === 'e') return checkedError(text);
  if (!value && !child(node, 'f')) return null;
  const number = numberValue(text);
  if (isDate) return fromSerial(number, date1904);
  return number;
}

export function readValue(
  node: XmlNode,
  strings: readonly SharedString[],
  date1904: boolean,
  isDate: boolean,
  address: string,
  shared: Map<number, Range>,
): StoredCellValue {
  if (node.name !== 'c') invalid();
  const formula = child(node, 'f');
  const tags = new Set<string>();
  for (const item of node.children) {
    if (item.uri !== node.uri || !['v', 'f', 'is'].includes(item.name) || tags.has(item.name))
      invalid();
    tags.add(item.name);
  }
  if (tags.has('is') && (node.attrs.t !== 'inlineStr' || tags.size > 1)) invalid();
  const result = rawValue(node, node.attrs.t, strings, date1904, isDate);
  if (!formula) return result;
  if (result && typeof result === 'object' && 'richText' in result) invalid('UNSUPPORTED');
  if (formula.children.length) invalid();
  const cache = result === null ? {} : { result };
  const { t = 'normal', si, ref } = formula.attrs;
  const text = decodeText(formula.text);
  if (t === 'normal') return { formula: text, ...cache };
  if (t !== 'array' && t !== 'shared') invalid('UNSUPPORTED');
  if (t === 'shared') {
    if (si === undefined || !/^\d{1,10}$/.test(si) || Number(si) > 0xffffffff) invalid();
    const index = Number(si);
    const master = shared.get(index);
    if (!text) {
      if (!master || ref !== undefined || !master.contains(address)) invalid();
      return { sharedFormula: master.tl, ...cache };
    }
    if (master) invalid();
  } else if (si !== undefined) invalid();
  if (!ref) invalid();
  const range = Range.parseCorners(ref);
  if (range.tl !== address) invalid();
  if (t === 'shared') shared.set(Number(si), range);
  return { formula: text, shareType: t, ref: range.range, ...cache };
}
