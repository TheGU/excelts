import { copyStyle, type CellStyle } from '../../core/style.js';
import { readFont } from '../font.js';
import { readFill } from '../fill.js';
import { readBorder } from '../border.js';
import { readAlignment, readProtection } from '../xf.js';
import { child, children, type XmlNode } from './node.js';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const builtins = new Map<number, string>([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'],
  [40, '#,##0.00;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [49, '@'],
]);

export function isDateFormat(code: string | undefined): boolean {
  if (!code) return false;
  const normalized = code
    .replace(/\\./g, '')
    .replace(/"[^"]*"/g, '')
    .replace(/\[(?![hms]+\])[^\]]*\]/gi, '')
    .replace(/[_*]./g, '')
    .toLowerCase();
  return /[ymdhs]/.test(normalized);
}

function entries(root: XmlNode, tag: string): XmlNode[] {
  const container = child(root, tag);
  return container ? children(container, tag === 'numFmts' ? 'numFmt' : tag.slice(0, -1)) : [];
}
function numberAttr(node: XmlNode | undefined, attr: string, fallback = 0): number {
  if (!node || node.attrs[attr] === undefined) return fallback;
  const value = Number(node.attrs[attr]);
  if (!Number.isSafeInteger(value) || value < 0) throw new RangeError('Invalid style reference');
  return value;
}
function referenced<T>(items: T[], id: number): T {
  const item = items[id];
  if (item === undefined) throw new RangeError('Style reference is out of range');
  return item;
}
export function readStyles(root: XmlNode): CellStyle[] {
  if (root.name !== 'styleSheet' || root.uri !== MAIN) throw new RangeError('Invalid styles root');
  const custom = new Map<number, string>();
  const numFmts = child(root, 'numFmts');
  if (numFmts)
    for (const item of children(numFmts, 'numFmt')) {
      const id = numberAttr(item, 'numFmtId');
      if (id < 164 || custom.has(id) || !item.attrs.formatCode)
        throw new RangeError('Invalid custom number format');
      custom.set(id, item.attrs.formatCode);
    }
  const fonts = entries(root, 'fonts').map((node) => readFont(node));
  const fills = entries(root, 'fills').map((node) => copyStyle({ fill: readFill(node) }).fill);
  const borders = entries(root, 'borders').map(readBorder);
  const xfs = child(root, 'cellXfs');
  if (!xfs) throw new RangeError('Missing cell formats');
  return children(xfs, 'xf').map((xf) => {
    const fmtId = numberAttr(xf, 'numFmtId');
    const fontId = numberAttr(xf, 'fontId');
    const fillId = numberAttr(xf, 'fillId');
    const fmt = custom.get(fmtId) ?? builtins.get(fmtId);
    if (fmtId !== 0 && fmt === undefined) throw new RangeError('Unknown number format reference');
    const font = fontId === 0 ? undefined : referenced(fonts, fontId);
    const fill = fillId === 0 ? undefined : referenced(fills, fillId);
    const borderId = numberAttr(xf, 'borderId');
    const border = borderId ? referenced(borders, borderId) : undefined;
    const align = child(xf, 'alignment');
    const protection = child(xf, 'protection');
    return copyStyle({
      ...(fmt !== undefined && { numFmt: fmt }),
      ...(font && { font }),
      ...(fill && { fill }),
      ...(align && { alignment: readAlignment(align) }),
      ...(protection && { protection: readProtection(protection) }),
      ...(border && { border }),
    });
  });
}
