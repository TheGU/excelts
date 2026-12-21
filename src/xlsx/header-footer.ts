import { escapeText, decodeText } from './xml.js';
import { child, type XmlNode } from './reader/node.js';

import type { HeaderFooter } from '../core/header-footer.js';
const flags = ['differentFirst', 'differentOddEven'] as const;
const fields = [
  'oddHeader',
  'oddFooter',
  'evenHeader',
  'evenFooter',
  'firstHeader',
  'firstFooter',
] as const;

export function headerFooterXml(input: HeaderFooter): string {
  const attrs = flags
    .map((key) => {
      const value = input[key];
      if (value === undefined || value === false) return '';
      if (typeof value !== 'boolean') throw new TypeError(`Invalid ${key}`);
      return ` ${key}="1"`;
    })
    .join('');
  const body = fields
    .map((key) => {
      const value = input[key];
      if (value == null || value === '') return '';
      if (typeof value !== 'string' || !value.isWellFormed()) throw new TypeError(`Invalid ${key}`);
      return `<${key}>${escapeText(value)}</${key}>`;
    })
    .join('');
  return attrs || body ? `<headerFooter${attrs}>${body}</headerFooter>` : '';
}

export function readHeaderFooter(node: XmlNode): HeaderFooter {
  const result: HeaderFooter = {};
  for (const key of flags) {
    const value = node.attrs[key];
    if (value === undefined) continue;
    if (!['1', '0', 'true', 'false'].includes(value)) throw new RangeError(`Invalid ${key}`);
    result[key] = value === '1' || value === 'true';
  }
  for (const key of fields) {
    const element = child(node, key);
    if (element) result[key] = decodeText(element.text);
  }
  return result;
}
