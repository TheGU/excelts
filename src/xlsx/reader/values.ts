import { readFont } from '../font.js';
import { supported } from '../style-fields.js';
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
import { child, children, type XmlNode } from './node.js';
import { invalid } from './budget.js';

import { decodeText } from '../xml.js';
export { decodeText };
export type SharedString = string | CellRichTextValue;

function readRun(run: XmlNode): RichText {
  const text = decodeText(child(run, 't')?.text ?? '');
  const props = child(run, 'rPr');
  const font = props && supported('font', readFont(props, true));
  return font ? { text, font } : { text };
}

// Pronunciation guides and extensions can follow the displayed text. Their
// nested t elements are annotations, never part of the string or its runs.
export function readString(node: XmlNode): SharedString {
  const runs = children(node, 'r');
  if (runs.length) return richValue(runs.map(readRun));
  return decodeText(child(node, 't')?.text ?? '');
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
  // Several producers write an empty value for a blank cell.
  if (!text && type !== 'inlineStr' && (type !== 'str' || (child(node, 'f') && !value)))
    return null;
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
    return inline ? readString(inline) : null;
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
    if (item.uri !== node.uri || !['v', 'f', 'is'].includes(item.name)) continue;
    if (tags.has(item.name)) invalid();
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
  // The inputs of a what-if table have no model. Keep the value it computed.
  if (t === 'dataTable') return result;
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
  const bounds = t === 'array' ? range.shortRange : range.range;
  return { formula: text, shareType: t, ref: bounds, ...cache };
}
