import type { Font } from '../core/style.js';
import { readColor, colorXml } from './color.js';
import { child, type XmlNode } from './reader/node.js';
import { decodeText, escapeAttribute } from './xml.js';

export function fontProperties(font: Font, rich = false): string {
  const name = font.name ?? (rich ? undefined : 'Calibri');
  const size = font.size ?? (rich ? undefined : 11);
  const underline = font.underline;
  return [
    name === undefined ? '' : `<${rich ? 'rFont' : 'name'} val="${escapeAttribute(name)}"/>`,
    font.charset === undefined ? '' : `<charset val="${font.charset}"/>`,
    font.family === undefined ? '' : `<family val="${font.family}"/>`,
    font.bold ? '<b/>' : '',
    font.italic ? '<i/>' : '',
    font.strike ? '<strike/>' : '',
    font.outline ? '<outline/>' : '',
    font.color ? colorXml('color', font.color) : '',
    size === undefined ? '' : `<sz val="${size}"/>`,
    underline === true ? '<u/>' : underline ? `<u val="${underline}"/>` : '',
    font.vertAlign ? `<vertAlign val="${font.vertAlign}"/>` : '',
    font.scheme ? `<scheme val="${font.scheme}"/>` : '',
  ].join('');
}

export function readFont(node: XmlNode, rich = false): Font {
  const get = (name: string) => child(node, name)?.attrs.val;
  const enabled = (name: string) =>
    !!child(node, name) && !['false', '0'].includes(get(name) ?? '');
  const name = get(rich ? 'rFont' : 'name');
  const size = get('sz'),
    family = get('family'),
    charset = get('charset');
  const scheme = get('scheme') as Font['scheme'];
  const vertAlign = get('vertAlign') as Font['vertAlign'] | 'baseline';
  const color = readColor(child(node, 'color'));
  const u = get('u');
  const underline = enabled('u') ? ((u ?? true) as NonNullable<Font['underline']>) : false;
  return {
    ...(name !== undefined && { name: decodeText(name) }),
    ...(size !== undefined && { size: Number(size) }),
    ...(family !== undefined && { family: Number(family) }),
    ...(charset !== undefined && { charset: Number(charset) }),
    ...(scheme && { scheme }),
    ...(vertAlign && vertAlign !== 'baseline' && { vertAlign }),
    ...(color && { color }),
    ...((!rich || enabled('b')) && { bold: enabled('b') }),
    ...((!rich || enabled('i')) && { italic: enabled('i') }),
    ...((!rich || underline) && { underline }),
    ...(enabled('strike') && { strike: true }),
    ...(enabled('outline') && { outline: true }),
  };
}
