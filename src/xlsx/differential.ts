import { copyStyle, type CellStyle } from '../core/style.js';
import { borderXml, readBorder } from './border.js';
import { fillXml, readFill } from './fill.js';
import { fontProperties, readFont } from './font.js';
import { alignmentXml, protectionXml, readAlignment, readProtection } from './xf.js';
import { decodeText, escapeAttribute } from './xml.js';
import { child, children, type XmlNode } from './reader/node.js';

export function differentialXml(
  { font, fill, numFmt, border, alignment, protection }: CellStyle,
  formatId: number,
): string {
  return [
    '<dxf>',
    font ? `<font>${fontProperties(font, false, true)}</font>` : '',
    numFmt ? `<numFmt numFmtId="${formatId}" formatCode="${escapeAttribute(numFmt)}"/>` : '',
    fill ? fillXml(fill) : '',
    alignment ? alignmentXml(alignment) : '',
    border ? borderXml(border) : '',
    protection ? protectionXml(protection) : '',
    '</dxf>',
  ].join('');
}
export function readDifferentials(root: XmlNode): CellStyle[] {
  const dxfs = child(root, 'dxfs');
  return dxfs
    ? children(dxfs, 'dxf').map((node) => {
        const font = child(node, 'font'),
          fill = child(node, 'fill'),
          numFmt = child(node, 'numFmt')?.attrs.formatCode;
        const alignment = child(node, 'alignment'),
          border = child(node, 'border'),
          protection = child(node, 'protection');
        return copyStyle({
          ...(font && { font: readFont(font, false, true) }),
          ...(numFmt && { numFmt: decodeText(numFmt) }),
          ...(fill && { fill: readFill(fill) }),
          ...(alignment && { alignment: readAlignment(alignment) }),
          ...(border && { border: readBorder(border) }),
          ...(protection && { protection: readProtection(protection) }),
        });
      })
    : [];
}
