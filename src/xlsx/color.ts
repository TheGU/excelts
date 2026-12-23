import { copyColor, type Color } from '../core/style.js';
import type { XmlNode } from './reader/node.js';

export function colorXml(tag: string, color: Color): string {
  const { argb, theme, indexed, auto, tint } = color;
  const attr =
    argb !== undefined
      ? `rgb="${argb}"`
      : theme !== undefined
        ? `theme="${theme}"`
        : indexed !== undefined
          ? `indexed="${indexed}"`
          : `auto="${Number(auto ?? true)}"`;
  return `<${tag} ${attr}${tint === undefined ? '' : ` tint="${tint}"`}/>`;
}
export function readColor(node: XmlNode | undefined): Color | undefined {
  if (!node) return undefined;
  const { rgb, theme, indexed, auto, tint } = node.attrs;
  // OOXML has one source per element even when an editable color has two fields.
  const sources = [rgb, theme, indexed, auto].filter((v) => v !== undefined);
  if (!sources.length) return undefined;
  if (sources.length !== 1) throw new RangeError('Conflicting color sources');
  return copyColor({
    ...(rgb !== undefined && { argb: rgb }),
    ...(theme !== undefined && { theme: Number(theme) }),
    ...(indexed !== undefined && { indexed: Number(indexed) }),
    ...(auto !== undefined && { auto: auto === '1' || auto === 'true' }),
    ...(tint !== undefined && { tint: Number(tint) }),
  });
}
