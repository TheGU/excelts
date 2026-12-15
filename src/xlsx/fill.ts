import type { Fill, FillPatterns } from '../core/style.js';
import { colorXml, readColor } from './color.js';
import { child, children, type XmlNode } from './reader/node.js';

const attr = (name: string, value: string | number): string => ` ${name}="${value}"`;

export function fillXml(fill: Fill): string {
  if (fill.type === 'pattern') {
    const pattern = fill.pattern;
    const fg = fill.fgColor ? colorXml('fgColor', fill.fgColor) : '';
    const bg = fill.bgColor ? colorXml('bgColor', fill.bgColor) : '';
    return `<fill><patternFill${attr('patternType', pattern)}>${fg}${bg}</patternFill></fill>`;
  }
  const stops = fill.stops
    .map(({ position, color }) => `<stop position="${position}">${colorXml('color', color)}</stop>`)
    .join('');
  if (fill.gradient === 'angle')
    return `<fill><gradientFill${attr('type', 'linear')}${attr('degree', fill.degree)}>${stops}</gradientFill></fill>`;
  const { left, top } = fill.center;
  return `<fill><gradientFill type="path" left="${left}" right="${left}" top="${top}" bottom="${top}">${stops}</gradientFill></fill>`;
}

export function readFill(node: XmlNode): Fill | undefined {
  const pattern = child(node, 'patternFill');
  if (pattern) {
    const kind = pattern.attrs.patternType;
    if (!kind) return undefined;
    const fgColor = readColor(child(pattern, 'fgColor'));
    const bgColor = readColor(child(pattern, 'bgColor'));
    return {
      type: 'pattern',
      pattern: kind as FillPatterns,
      ...(fgColor && { fgColor }),
      ...(bgColor && { bgColor }),
    };
  }
  const gradient = child(node, 'gradientFill');
  if (!gradient) return undefined;
  const stops = children(gradient, 'stop').map((stop) => {
    const color = readColor(child(stop, 'color'));
    if (!color || stop.attrs.position === undefined) throw new RangeError('Invalid gradient stop');
    return { position: Number(stop.attrs.position), color };
  });
  if (gradient.attrs.type && !['linear', 'path'].includes(gradient.attrs.type))
    throw new RangeError('Invalid gradient type');
  if (gradient.attrs.type === 'path') {
    return {
      type: 'gradient',
      gradient: 'path',
      center: { left: Number(gradient.attrs.left ?? 0.5), top: Number(gradient.attrs.top ?? 0.5) },
      stops,
    };
  }
  return { type: 'gradient', gradient: 'angle', degree: Number(gradient.attrs.degree ?? 0), stops };
}
