import { pathCenter, type Fill, type FillPatterns } from '../core/style.js';
import { colorXml, readColor } from './color.js';
import { optional } from './reader/budget.js';
import { child, children, type XmlNode } from './reader/node.js';

const attr = (name: string, value: string | number): string => ` ${name}="${value}"`;

export function fillXml(fill: Fill): string {
  if (fill.type === 'pattern') {
    const pattern = fill.pattern;
    const fg = fill.fgColor ? colorXml('fgColor', fill.fgColor) : '';
    const bg = fill.bgColor ? colorXml('bgColor', fill.bgColor) : '';
    const type = pattern === undefined ? '' : attr('patternType', pattern);
    return `<fill><patternFill${type}>${fg}${bg}</patternFill></fill>`;
  }
  const stops = fill.stops
    .map(({ position, color }) => `<stop position="${position}">${colorXml('color', color)}</stop>`)
    .join('');
  if (fill.gradient === 'angle')
    return `<fill><gradientFill${attr('type', 'linear')}${attr('degree', fill.degree)}>${stops}</gradientFill></fill>`;
  const { left, top, right = left, bottom = top } = fill.center;
  return `<fill><gradientFill type="path" left="${left}" right="${right}" top="${top}" bottom="${bottom}">${stops}</gradientFill></fill>`;
}

export function readFill(node: XmlNode, differential = false): Fill | undefined {
  const pattern = child(node, 'patternFill');
  if (pattern) {
    const fgColor = readColor(child(pattern, 'fgColor'));
    const bgColor = readColor(child(pattern, 'bgColor'));
    // Excel omits the type of a solid fill in a differential format.
    const solid = differential && (fgColor || bgColor) ? 'solid' : undefined;
    const kind = pattern.attrs.patternType ?? solid;
    // Colors without a pattern type are still part of the style.
    if (!kind && !fgColor && !bgColor) return undefined;
    return {
      type: 'pattern',
      ...(kind !== undefined && { pattern: kind as FillPatterns }),
      ...(fgColor && { fgColor }),
      ...(bgColor && { bgColor }),
    } as Fill;
  }
  const gradient = child(node, 'gradientFill');
  if (!gradient) return undefined;
  const stops = children(gradient, 'stop').map((stop) => {
    const color = readColor(child(stop, 'color'));
    return color && { position: Number(stop.attrs.position), color };
  });
  if (!stops.every((stop) => stop !== undefined)) return undefined;
  if (gradient.attrs.type === 'path') {
    // In OOXML each omitted edge defaults independently to zero.
    const { left = 0, top = 0, right = 0, bottom = 0 } = gradient.attrs;
    const center = optional(() =>
      pathCenter({
        left: Number(left),
        top: Number(top),
        right: Number(right),
        bottom: Number(bottom),
      }),
    );
    return center && { type: 'gradient', gradient: 'path', center, stops };
  }
  return { type: 'gradient', gradient: 'angle', degree: Number(gradient.attrs.degree ?? 0), stops };
}
