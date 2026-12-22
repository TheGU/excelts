import { escapeText, decodeText } from './xml.js';
import { child, type XmlNode } from './reader/node.js';

import {
  captureHeaderFooter,
  headerFlags as flags,
  headerFields as fields,
  type HeaderFooter,
} from '../core/header-footer.js';

export function headerFooterXml(input: HeaderFooter): string {
  const settings = captureHeaderFooter(input);
  const attrs = flags.map((key) => (settings[key] ? ` ${key}="1"` : '')).join('');
  const body = fields
    .map((key) => {
      const value = settings[key];
      return value ? `<${key}>${escapeText(value)}</${key}>` : '';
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
