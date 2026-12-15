import { borderSides, type Borders, type BorderDiagonal, type BorderStyle } from '../core/style.js';
import { readColor, colorXml } from './color.js';
import { child, type XmlNode } from './reader/node.js';

export function borderXml(border: Borders): string {
  const sides = borderSides.map((key) => {
    const side = border[key];
    const style = side?.style ? ` style="${side.style}"` : '';
    return side?.color
      ? `<${key}${style}>${colorXml('color', side.color)}</${key}>`
      : `<${key}${style}/>`;
  });
  const up = border.diagonal?.up ? ' diagonalUp="1"' : '';
  const down = border.diagonal?.down ? ' diagonalDown="1"' : '';
  return `<border${up}${down}>${sides.join('')}</border>`;
}

export function readBorder(node: XmlNode): Borders {
  const border: Partial<Record<keyof Borders, BorderDiagonal>> = {};
  for (const key of borderSides) {
    const side = child(node, key);
    if (!side) continue;
    const style = side.attrs.style as BorderStyle | 'none' | undefined;
    const color = readColor(child(side, 'color'));
    const up = key === 'diagonal' && ['1', 'true'].includes(node.attrs.diagonalUp ?? '');
    const down = key === 'diagonal' && ['1', 'true'].includes(node.attrs.diagonalDown ?? '');
    if ((style && style !== 'none') || color || up || down)
      border[key] = {
        ...(style && style !== 'none' && { style }),
        ...(color && { color }),
        ...(up && { up }),
        ...(down && { down }),
      };
  }
  return border;
}
