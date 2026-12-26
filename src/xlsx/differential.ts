import { copyStyle, type CellStyle } from '../core/style.js';
import { borderXml, readBorder } from './border.js';
import { fillXml, readFill } from './fill.js';
import { fontProperties, readFont } from './font.js';
import { alignmentXml, protectionXml, readAlignment, readProtection } from './xf.js';
import { readFormatCode, supported } from './style-fields.js';
import { escapeAttribute } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';

export function differentialXml(
  { font, fill, numFmt, border, alignment, protection }: CellStyle,
  formatId: number,
  tag = 'dxf',
): string {
  return [
    `<${tag}>`,
    font ? `<font>${fontProperties(font, false, true)}</font>` : '',
    numFmt ? `<numFmt numFmtId="${formatId}" formatCode="${escapeAttribute(numFmt)}"/>` : '',
    fill ? fillXml(fill) : '',
    alignment ? alignmentXml(alignment) : '',
    border ? borderXml(border) : '',
    protection ? protectionXml(protection) : '',
    `</${tag}>`,
  ].join('');
}
export function readDifferentials(root: XmlNode): CellStyle[] {
  const dxfs = child(root, 'dxfs');
  return dxfs ? children(dxfs, 'dxf').map(readDifferential) : [];
}

// The file's number format ID, which conditional styles report like ExcelJS.
export const differentialFormatIds = new WeakMap<CellStyle, number>();

export function readDifferential(node: XmlNode): CellStyle {
  const font = child(node, 'font'),
    fill = child(node, 'fill'),
    format = child(node, 'numFmt')?.attrs,
    numFmt = format?.formatCode;
  const alignment = child(node, 'alignment'),
    border = child(node, 'border'),
    protection = child(node, 'protection');
  const code = numFmt && readFormatCode(numFmt);
  const style = copyStyle({
    ...(font && { font: supported('font', readFont(font, false, true)) }),
    ...(code && { numFmt: code }),
    ...(fill && { fill: supported('fill', readFill(fill, true)) }),
    ...(alignment && { alignment: supported('alignment', readAlignment(alignment)) }),
    ...(border && { border: supported('border', readBorder(border)) }),
    ...(protection && { protection: readProtection(protection) }),
  });
  if (code) differentialFormatIds.set(style, Number(format!.numFmtId));
  return style;
}
