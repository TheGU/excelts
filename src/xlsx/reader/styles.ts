import type { ValueType } from '../../core/enums.js';
import { cachedRegistration } from './style-registration.js';
import { Styles, styleXmlMethods } from '../styles.js';
import { readFormatCode, supported } from '../style-fields.js';
import { builtinFormatCode, isLocaleDate } from '../number-formats.js';
import { StyleEditor } from '../../core/field-editor.js';
import { readDifferential } from '../differential.js';
import {
  checkedDefaultFont,
  copyStyle,
  formatDetails,
  isLocaleFormat,
  isSnapshot,
  type CellStyle,
} from '../../core/style.js';
import type { ModelDetails } from '../../workbook-model.js';
import { readFont } from '../font.js';
import { readFill } from '../fill.js';
import { readBorder } from '../border.js';
import { flag, readAlignment, readProtection } from '../xf.js';
import { decodeText, spreadsheet } from '../xml.js';
import { styleModel } from '../../core/cell-model.js';
import { checkedCellStyles, checkedPalette, isBuiltinStyle, isStyleLevel } from '../cell-styles.js';
import { optional } from './budget.js';
import { child, children, type XmlNode } from './node.js';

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

const dates = new WeakMap<CellStyle, boolean>();
/** Cells share the snapshot of their format, so test each one only once. */
export function isDateStyle(style: CellStyle): boolean {
  let known = dates.get(style);
  if (known === undefined) {
    known = isDateFormat(style.numFmt) || isLocaleDate(formatDetails(style).numFmtId);
    if (isSnapshot(style)) dates.set(style, known);
  }
  return known;
}

function entries(root: XmlNode, table: string, name = table.slice(0, -1)): XmlNode[] {
  const container = child(root, table);
  return container ? children(container, name) : [];
}
function numberAttr(node: XmlNode | undefined, attr: string, fallback = 0): number {
  if (!node || node.attrs[attr] === undefined) return fallback;
  const value = Number(node.attrs[attr]);
  return Number.isSafeInteger(value) && value >= 0 ? value : fallback;
}
function cellFields(xf: XmlNode): Pick<CellStyle, 'alignment' | 'protection'> {
  const align = child(xf, 'alignment');
  const protection = child(xf, 'protection');
  return {
    ...(align && { alignment: supported('alignment', readAlignment(align)) }),
    // Ordinary cell formats have implicit defaults. Differential records
    // keep only explicit flags so they can overlay an existing format.
    ...(protection && {
      protection: { locked: true, hidden: false, ...readProtection(protection) },
    }),
  };
}

function readCellStyles(root: XmlNode, format: (xf: XmlNode) => CellStyle) {
  const records = entries(root, 'cellStyleXfs', 'xf').map(format);
  const listed = entries(root, 'cellStyles').flatMap(({ attrs }) => {
    const xfId = Number(attrs.xfId || NaN);
    const style = records[xfId];
    if (!style) return [];
    const builtinId = Number(attrs.builtinId || NaN);
    const iLevel = Number(attrs.iLevel || NaN);
    return {
      name: decodeText(attrs.name ?? ''),
      ...(isBuiltinStyle(builtinId) && { builtinId }),
      ...(isStyleLevel(iLevel) && { iLevel }),
      ...(flag(attrs.hidden) && { hidden: true }),
      ...(flag(attrs.customBuiltin) && { customBuiltin: true }),
      style: styleModel(style),
      xfId,
    };
  });
  const cellStyles = checkedCellStyles(listed, true);
  // Cells refer to the first name of a record. Normal goes without saying.
  const kept = new Set(cellStyles?.slice(1).map(({ name }) => name));
  const names = new Map<number, string>();
  for (const { name, xfId } of listed)
    if (kept.has(name) && !names.has(xfId)) names.set(xfId, name);
  return { cellStyles, names };
}

const noFill: CellStyle['fill'] = Object.freeze({ type: 'pattern', pattern: 'none' });

function readTable<T>(
  root: XmlNode,
  format: (style: CellStyle, fontId: number, fillId: number, borderId: number) => T,
) {
  if (root.name !== 'styleSheet' || root.uri !== spreadsheet)
    throw new RangeError('Invalid styles root');
  // A file can also localize a built-in format by repeating its ID here.
  const custom = new Map<number, string>();
  for (const item of entries(root, 'numFmts')) {
    const id = numberAttr(item, 'numFmtId'),
      code = readFormatCode(item.attrs.formatCode ?? '');
    if (id && code) custom.set(id, code);
  }
  const fonts = entries(root, 'fonts').map((node) => supported('font', readFont(node)));
  // Applications draw no fill for the first record, whatever it holds.
  const fills = entries(root, 'fills').map((node, i) =>
    i ? supported('fill', readFill(node)) : noFill,
  );
  const borders = entries(root, 'borders').map((node) => supported('border', readBorder(node)));
  const { cellStyles, names } = readCellStyles(root, (xf) => {
    // A cell style can leave a component to the cell. Only then is it absent here.
    const part = <T>(name: string, value: T) =>
      flag(xf.attrs['apply' + name]) === false ? undefined : value;
    const fmtId = numberAttr(xf, 'numFmtId');
    const { alignment = {}, protection = {} } = cellFields(xf);
    return copyStyle(
      {
        numFmt: part('NumberFormat', custom.get(fmtId) ?? builtinFormatCode(fmtId)),
        font: part('Font', fonts[numberAttr(xf, 'fontId')]),
        fill: part('Fill', fills[numberAttr(xf, 'fillId')]),
        border: part('Border', borders[numberAttr(xf, 'borderId')]),
        alignment: part('Alignment', alignment),
        protection: part('Protection', protection),
      },
      { numFmtId: part('NumberFormat', isLocaleFormat(fmtId) ? fmtId : undefined) },
    );
  });
  const styles = entries(root, 'cellXfs', 'xf').map((xf) => {
    const fmtId = numberAttr(xf, 'numFmtId');
    const fontId = numberAttr(xf, 'fontId');
    const fillId = numberAttr(xf, 'fillId');
    // Zero is also the placeholder in font-only formats. An implicit General
    // on a row must not shadow the column's number format on unmerge.
    const applied = xf.attrs.applyNumberFormat;
    const fmt =
      fmtId || applied === '1' || applied === 'true'
        ? (custom.get(fmtId) ?? builtinFormatCode(fmtId))
        : undefined;
    const retained = isLocaleFormat(fmtId) ? fmtId : undefined;
    const borderId = numberAttr(xf, 'borderId');
    // A reference to a missing component has no effect.
    const font = fonts[fontId];
    const fill = fills[fillId];
    const border = borders[borderId];
    const style = copyStyle(
      {
        ...(fmt !== undefined && { numFmt: fmt }),
        ...(font && { font }),
        ...(fill && { fill }),
        ...cellFields(xf),
        ...(border && { border }),
      },
      {
        numFmtId: retained,
        quotePrefix: flag(xf.attrs.quotePrefix) || undefined,
        cellStyle: names.get(numberAttr(xf, 'xfId')),
      },
    );
    return format(style, fontId, fillId, borderId);
  });
  const defaultFont = fonts[0] && checkedDefaultFont(fonts[0]);
  const palette = child(root, 'colors');
  const colors = palette ? entries(palette, 'indexedColors', 'rgbColor').slice(0, 64) : [];
  const indexedColors = optional(() => checkedPalette(colors.map(({ attrs }) => attrs.rgb ?? '')));
  const details: ModelDetails = {
    ...(defaultFont && { defaultFont }),
    ...(cellStyles && { cellStyles }),
    ...(indexedColors?.length && { indexedColors }),
  };
  return { styles, custom, details };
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
export function documentStyles(root: XmlNode): {
  styles: StyleEditor[];
  custom: ReadonlyMap<number, string>;
  details: ModelDetails;
} {
  const font = componentSlots<CellStyle['font']>();
  const fill = componentSlots<CellStyle['fill']>();
  const border = componentSlots<CellStyle['border']>();
  return readTable(
    root,
    (style, fontId, fillId, borderId) =>
      new StyleEditor(style, undefined, {
        font: font(fontId),
        fill: fill(fillId),
        border: border(borderId),
      }),
  );
}

// Resolve only views created by this codec.
const streamTables = new WeakMap<object, readonly CellStyle[]>();
export function streamStyleTable(view: unknown) {
  return view !== null && typeof view === 'object' ? streamTables.get(view) : undefined;
}

export function streamStyles(source?: { root: XmlNode; bytes: Uint8Array }) {
  const root = source?.root;
  const table = root && readTable(root, (style) => style);
  const styles = table?.styles ?? [];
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
  // Never add caller-created records to streamTables. Only validated source
  // styles may resolve row references, including in standalone worksheets.
  const registry =
    source && table
      ? { cached: cachedRegistration(source.root, source.bytes, table.custom, nodes.length) }
      : { local: new Styles().view(() => {}) };
  const snapshot = () => (registry.cached ? registry.cached.xml() : registry.local.xml);
  const view = {
    get xml() {
      return snapshot();
    },
    ...styleXmlMethods(snapshot),
    addStyleModel(model: CellStyle, type?: ValueType): number {
      if (!registry.local) throw new TypeError('Cached cell formats are read-only');
      return registry.local.addStyleModel(model, type);
    },
    addDxfStyle(model: CellStyle): number {
      return registry.cached ? registry.cached.add(model) : registry.local.addDxfStyle(model);
    },
    getStyleModel(id: number): CellStyle | null {
      if (registry.local) return registry.local.getStyleModel(id);
      if (!Number.isInteger(id)) return null;
      const style = styles[id];
      if (!style) return null;
      if (style.numFmt !== 'General') return style;
      let model = models.get(id);
      if (!model) {
        const { numFmt: _, ...rest } = style;
        models.set(id, (model = Object.freeze(rest)));
      }
      return model;
    },
    getDxfStyle(id: number) {
      if (!Number.isInteger(id)) return undefined;
      if (registry.local) return registry.local.getDxfStyle(id);
      return differentials[id] ?? registry.cached.get(id);
    },
  };
  // Inspecting the reader as JSON should neither decode nor include the input.
  Object.defineProperty(view, 'xml', { enumerable: false });
  streamTables.set(view, styles);
  return { styles, view: Object.freeze(view), defaultFont: table?.details.defaultFont };
}
