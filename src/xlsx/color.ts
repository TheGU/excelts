import { copyColor, type Color } from '../core/style.js';
import { optional } from './reader/budget.js';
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
  const sources: Color[] = [
    ...(rgb !== undefined ? [{ argb: rgb }] : []),
    ...(theme !== undefined ? [{ theme: Number(theme) }] : []),
    ...(indexed !== undefined ? [{ indexed: Number(indexed) }] : []),
    ...(auto !== undefined ? [{ auto: auto === '1' || auto === 'true' }] : []),
  ];
  for (const source of sources) {
    const color = optional(() => copyColor(source));
    if (color && tint !== undefined)
      return optional(() => copyColor({ ...source, tint: Number(tint) })) ?? color;
    if (color) return color;
  }
  return undefined;
}
