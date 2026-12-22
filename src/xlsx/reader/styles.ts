import { StyleEditor } from '../../core/field-editor.js';
import { readDifferential } from '../differential.js';
import { copyStyle, defaultStyle, type CellStyle } from '../../core/style.js';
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
function readTable<T>(
  root: XmlNode,
  format: (style: CellStyle, fontId: number, fillId: number, borderId: number) => T,
) {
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
  const styles = children(xfs, 'xf').map((xf) => {
    const fmtId = numberAttr(xf, 'numFmtId');
    const fontId = numberAttr(xf, 'fontId');
    const fillId = numberAttr(xf, 'fillId');
    // Zero is also the placeholder in font-only formats. An implicit General
    // on a row must not shadow the column's number format on unmerge.
    const applied = xf.attrs.applyNumberFormat;
    const fmt =
      fmtId || applied === '1' || applied === 'true'
        ? (custom.get(fmtId) ?? builtins.get(fmtId))
        : undefined;
    if (fmtId !== 0 && fmt === undefined) throw new RangeError('Unknown number format reference');
    const font = fontId === 0 ? undefined : referenced(fonts, fontId);
    const fill = fillId === 0 ? undefined : referenced(fills, fillId);
    const borderId = numberAttr(xf, 'borderId');
    const border = borderId ? referenced(borders, borderId) : undefined;
    const align = child(xf, 'alignment');
    const protection = child(xf, 'protection');
    const style = copyStyle({
      ...(fmt !== undefined && { numFmt: fmt }),
      ...(font && { font }),
      ...(fill && { fill }),
      ...(align && { alignment: readAlignment(align) }),
      // Ordinary cell formats have implicit defaults. Differential records
      // keep only explicit flags so they can overlay an existing format.
      ...(protection && {
        protection: { locked: true, hidden: false, ...readProtection(protection) },
      }),
      ...(border && { border }),
    });
    return format(style, fontId, fillId, borderId);
  });
  return { styles, defaults: { font: fonts[0], fill: fills[0], border: borders[0] } };
}

export function readStyles(root: XmlNode): CellStyle[] {
  return readTable(root, (style) => style).styles;
}

// These tables belong to one document load. Component identity follows
// the reference in styles.xml even when two entries have identical contents.
function componentSlots<T>() {
  const slots = new Map<number, { value?: T }>();
  return (id: number) => {
    let slot = slots.get(id);
    if (!slot) {
      slot = {};
      slots.set(id, slot);
    }
    return slot;
  };
}
export function documentStyles(root: XmlNode) {
  const font = componentSlots<CellStyle['font']>();
  const fill = componentSlots<CellStyle['fill']>();
  const border = componentSlots<CellStyle['border']>();
  return readTable(
    root,
    (style, fontId, fillId, borderId) =>
      new StyleEditor(style, undefined, {
        ...(fontId && { font: font(fontId) }),
        ...(fillId && { fill: fill(fillId) }),
        ...(borderId && { border: border(borderId) }),
      }),
  ).styles;
}

// Cells inherit their defaults through the worksheet. Explicit lookups instead
// resolve component zero against the source file's own style table.
export function streamStyles(root?: XmlNode) {
  const table = root && readTable(root, (style) => style);
  const styles = table?.styles ?? [];
  const defaults = table ? copyStyle(table.defaults) : defaultStyle;
  const models = new Map<number, CellStyle>();
  const dxfs = root && child(root, 'dxfs');
  const nodes = dxfs ? children(dxfs, 'dxf') : [];
  const differentials = nodes.map((node) => {
    const style = readDifferential(node);
    const format = child(node, 'numFmt');
    return Object.freeze({
      alignment: style.alignment ?? null,
      border: style.border ?? null,
      fill: style.fill ?? null,
      font: style.font ?? null,
      numFmt: style.numFmt
        ? Object.freeze({ id: numberAttr(format, 'numFmtId'), formatCode: style.numFmt })
        : null,
      protection: style.protection ?? null,
    });
  });
  const view = Object.freeze({
    getStyleModel(id: number): CellStyle | null {
      if (!Number.isInteger(id)) return null;
      const style = styles[id];
      if (!style) return null;
      const known = models.get(id);
      if (known) return known;
      const font = style.font ?? defaults.font;
      const fill = style.fill ?? defaults.fill;
      const border = style.border ?? defaults.border;
      const model = Object.freeze({
        ...(style.numFmt && style.numFmt !== 'General' && { numFmt: style.numFmt }),
        ...(font && { font }),
        ...(border && { border }),
        ...(fill && { fill }),
        ...(style.alignment && { alignment: style.alignment }),
        ...(style.protection && { protection: style.protection }),
      });
      models.set(id, model);
      return model;
    },
    getDxfStyle(id: number) {
      return Number.isInteger(id) ? differentials[id] : undefined;
    },
  });
  return { styles, view };
}
