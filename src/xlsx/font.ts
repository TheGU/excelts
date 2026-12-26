import type { Font } from '../core/style.js';
import { readColor, colorXml } from './color.js';
import { child, type XmlNode } from './reader/node.js';
import { decodeText, escapeAttribute } from './xml.js';

// A differential format changes only what it names, so an off flag is written too.
export function fontProperties(font: Font, rich = false, differential = false): string {
  const { name, size, underline } = font;
  const toggle = (tag: string, on: boolean | undefined) =>
    on ? `<${tag}/>` : differential && on === false ? `<${tag} val="0"/>` : '';
  return [
    name === undefined ? '' : `<${rich ? 'rFont' : 'name'} val="${escapeAttribute(name)}"/>`,
    font.charset === undefined ? '' : `<charset val="${font.charset}"/>`,
    font.family === undefined ? '' : `<family val="${font.family}"/>`,
    toggle('b', font.bold),
    toggle('i', font.italic),
    toggle('strike', font.strike),
    toggle('condense', font.condense),
    toggle('extend', font.extend),
    toggle('outline', font.outline),
    toggle('shadow', font.shadow),
    font.color ? colorXml('color', font.color) : '',
    size === undefined ? '' : `<sz val="${size}"/>`,
    underline === true
      ? '<u/>'
      : underline
        ? `<u val="${underline}"/>`
        : differential && underline === false
          ? '<u val="none"/>'
          : '',
    font.vertAlign ? `<vertAlign val="${font.vertAlign}"/>` : '',
    font.scheme ? `<scheme val="${font.scheme}"/>` : '',
  ].join('');
}

const effectKeys = ['strike', 'outline', 'shadow', 'condense', 'extend'] as const;
export function readFont(node: XmlNode, rich = false, differential = false): Font {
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
  const effects: Partial<Record<(typeof effectKeys)[number], boolean>> = {};
  for (const key of effectKeys)
    if (differential ? child(node, key) : enabled(key)) effects[key] = enabled(key);
  return {
    ...(name !== undefined && { name: decodeText(name) }),
    // Other writers exceed the 409 points that Excel allows.
    ...(size !== undefined && { size: Math.min(Number(size), 409) }),
    ...(family !== undefined && { family: Number(family) }),
    ...(charset !== undefined && { charset: Number(charset) }),
    ...(scheme && { scheme }),
    ...(vertAlign && vertAlign !== 'baseline' && { vertAlign }),
    ...(color && { color }),
    // Rich text runs report only what is on. A differential format also says off.
    ...((rich ? enabled('b') : child(node, 'b')) && { bold: enabled('b') }),
    ...((rich ? enabled('i') : child(node, 'i')) && { italic: enabled('i') }),
    ...((rich ? underline : child(node, 'u')) && { underline }),
    ...effects,
  };
}
