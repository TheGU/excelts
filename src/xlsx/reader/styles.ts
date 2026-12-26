import type { ValueType } from '../../core/enums.js';
import { cachedRegistration } from './style-registration.js';
import { Styles, styleXmlMethods } from '../styles.js';
import { readFormatCode, supported } from '../style-fields.js';
import { builtinFormatCode } from '../number-formats.js';
import { StyleEditor } from '../../core/field-editor.js';
import { readDifferential } from '../differential.js';
import {
  checkedDefaultFont,
  copyStyle,
  defaultStyle,
  isLocaleFormat,
  type CellStyle,
} from '../../core/style.js';
import type { ModelDetails } from '../../workbook-model.js';
import { readFont } from '../font.js';
import { readFill } from '../fill.js';
import { readBorder } from '../border.js';
import { readAlignment, readProtection } from '../xf.js';
import { spreadsheet } from '../xml.js';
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

function entries(root: XmlNode, table: string, name = table.slice(0, -1)): XmlNode[] {
  const container = child(root, table);
  return container ? children(container, name) : [];
}
function numberAttr(node: XmlNode | undefined, attr: string, fallback = 0): number {
  if (!node || node.attrs[attr] === undefined) return fallback;
  const value = Number(node.attrs[attr]);
  return Number.isSafeInteger(value) && value >= 0 ? value : fallback;
}
// Font 0 of this shape is what the writer declares, so a format can leave it
// implicit. Any other first font must stay on the formats that select it.
function isWrittenDefault(font: CellStyle['font']): boolean {
  if (!font) return true;
  const { name, size, color, family = 2, scheme = 'minor', ...rest } = font;
  return (
    name === 'Calibri' &&
    size === 11 &&
    family === 2 &&
    scheme === 'minor' &&
    (!color || (color.theme === 1 && Object.keys(color).length === 1)) &&
    !Object.keys(rest).length
  );
}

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
  const fills = entries(root, 'fills').map((node) => supported('fill', readFill(node)));
  const borders = entries(root, 'borders').map((node) => supported('border', readBorder(node)));
  const baseFont = isWrittenDefault(fonts[0]) ? undefined : fonts[0];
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
    // Zero selects the workbook defaults. A missing component has no effect.
    const font = fontId ? fonts[fontId] : baseFont;
    const fill = fillId ? fills[fillId] : undefined;
    const border = borderId ? borders[borderId] : undefined;
    const align = child(xf, 'alignment');
    const protection = child(xf, 'protection');
    const style = copyStyle(
      {
        ...(fmt !== undefined && { numFmt: fmt }),
        ...(font && { font }),
        ...(fill && { fill }),
        ...(align && { alignment: supported('alignment', readAlignment(align)) }),
        // Ordinary cell formats have implicit defaults. Differential records
        // keep only explicit flags so they can overlay an existing format.
        ...(protection && {
          protection: { locked: true, hidden: false, ...readProtection(protection) },
        }),
        ...(border && { border }),
      },
      retained,
    );
    return format(style, fontId, fillId, borderId);
  });
  const defaults = { font: fonts[0], fill: fills[0], border: borders[0] };
  const defaultFont = fonts[0] && checkedDefaultFont(fonts[0]);
  return { styles, custom, defaults, details: { ...(defaultFont && { defaultFont }) } };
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
export function documentStyles(root: XmlNode): { styles: StyleEditor[]; details: ModelDetails } {
  const font = componentSlots<CellStyle['font']>();
  const fill = componentSlots<CellStyle['fill']>();
  const border = componentSlots<CellStyle['border']>();
  return readTable(
    root,
    (style, fontId, fillId, borderId) =>
      new StyleEditor(style, undefined, {
        ...((fontId || style.font) && { font: font(fontId) }),
        ...(fillId && { fill: fill(fillId) }),
        ...(borderId && { border: border(borderId) }),
      }),
  );
}

// Resolve only views created by this codec. The public lookup adds font,
// fill and border defaults that should not overwrite inherited row styles.
const streamTables = new WeakMap<object, readonly CellStyle[]>();
export function streamStyleTable(view: unknown) {
  return view !== null && typeof view === 'object' ? streamTables.get(view) : undefined;
}

export function streamStyles(source?: { root: XmlNode; bytes: Uint8Array }) {
  const root = source?.root;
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
