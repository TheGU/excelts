import type { CellValue, Scalar } from '../../core/value.js';
import { child, children, type XmlNode } from './node.js';
import { invalid } from './budget.js';

export function decodeText(s: string): string {
  return s.replace(/_x([0-9a-fA-F]{4})_/g, (_, hex: string) =>
    String.fromCharCode(parseInt(hex, 16)),
  );
}

export function readString(node: XmlNode): string {
  if (node.name !== 'si' && node.name !== 'is') invalid();
  const runs = children(node, 'r');
  if (runs.length) invalid('UNSUPPORTED');
  const text = child(node, 't');
  if (!text || node.children.length !== 1 || text.children.length) invalid();
  return decodeText(text.text);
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
  strings: readonly string[],
  date1904: boolean,
  isDate: boolean,
): Scalar | null {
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
    return inline ? readString(inline) : '';
  }
  if (type === 's') {
    if (!/^\d+$/.test(text)) invalid();
    const index = Number(text);
    if (!Number.isSafeInteger(index) || index < 0 || strings[index] === undefined) invalid();
    return strings[index]!;
  }
  if (type === 'str') return decodeText(text);
  if (type === 'b') {
    if (text === '0' || text === 'false') return false;
    if (text === '1' || text === 'true') return true;
    return invalid();
  }
  if (type === 'e') return invalid('UNSUPPORTED');
  if (!value && !child(node, 'f')) return null;
  const number = numberValue(text);
  if (isDate) {
    if (!date1904 && number >= 60 && number < 61) return number;
    const date = new Date(
      Date.UTC(date1904 ? 1904 : 1899, date1904 ? 0 : 11, date1904 ? 1 : 31) +
        Math.round(number * 86_400_000) -
        (!date1904 && number > 60 ? 86_400_000 : 0),
    );
    if (!Number.isFinite(date.getTime())) invalid();
    return date;
  }
  return number;
}

export function readValue(
  node: XmlNode,
  strings: readonly string[],
  date1904: boolean,
  isDate: boolean,
): CellValue {
  if (node.name !== 'c') invalid();
  const formula = child(node, 'f');
  const tags = new Set<string>();
  for (const item of node.children) {
    if (item.uri !== node.uri || !['v', 'f', 'is'].includes(item.name) || tags.has(item.name))
      invalid();
    tags.add(item.name);
  }
  if (tags.has('is') && (node.attrs.t !== 'inlineStr' || tags.size > 1)) invalid();
  if (formula?.attrs.t && formula.attrs.t !== 'normal') invalid('UNSUPPORTED');
  const result = rawValue(node, node.attrs.t, strings, date1904, isDate);
  return formula
    ? { formula: decodeText(formula.text), ...(result !== null && { result }) }
    : result;
}
