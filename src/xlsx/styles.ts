import { defaultImplicitStyleLimit } from './write-options.js';
import { builtinFormatId } from './number-formats.js';
import { differentialXml } from './differential.js';
import { fontProperties } from './font.js';
import { borderXml } from './border.js';
import { fillXml } from './fill.js';
import { alignmentXml, protectionXml } from './xf.js';
import {
  copyStyle,
  defaultStyle,
  isSnapshot,
  newWorkbookFont,
  retainedFormatId,
  type CellStyle,
  type Font,
  type Fill,
} from '../core/style.js';
import type { Cell } from '../core/cell.js';
import { StyleEditor } from '../core/field-editor.js';
import { ValueType } from '../core/enums.js';
import { declaration, escapeAttribute, spreadsheet } from './xml.js';

function fontXml(font: Font): string {
  return `<font>${fontProperties(font)}</font>`;
}

/** Generated XML has a fixed attribute order, independent of the input object's key order. */
class Records {
  readonly #ids = new Map<string, number>();
  constructor(...defaults: string[]) {
    for (const record of defaults) this.add(record);
  }
  add(record: string): number {
    const existing = this.#ids.get(record);
    if (existing !== undefined) return existing;
    const id = this.#ids.size;
    this.#ids.set(record, id);
    return id;
  }
  xml(tag: string, first?: string): string {
    const records = [...this.#ids.keys()];
    if (first !== undefined) records[0] = first;
    return `<${tag} count="${records.length}">${records.join('')}</${tag}>`;
  }
}

const base = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>';

// Both style views expose ExcelJS inspection hooks. Capture XML before calling
// a sink because the callback can register more formats.
export function styleXmlMethods(snapshot: () => string) {
  function toXml(model?: null): string {
    if (model != null) throw new TypeError('External style transform models are unsupported');
    return snapshot();
  }
  return {
    toXml,
    prepare(_model?: unknown, _options?: unknown): void {},
    reconcile(_model?: unknown, _options?: unknown): void {},
    render(sink: { writeXml(xml: string): void }, model?: null): void {
      const xml = toXml(model);
      sink.writeXml(xml);
    },
  };
}

export class Styles {
  constructor(
    readonly useStyles = true,
    private remainingImplicitCells = defaultImplicitStyleLimit,
    private readonly book: { readonly defaultFont: Font } = { defaultFont: newWorkbookFont },
    private readonly streaming = false,
  ) {
    // A streaming writer can choose its default font after writing rows. Until
    // then a cell with the same font needs a record of its own.
    this.#fonts = new Records(streaming ? '' : fontXml(book.defaultFont));
  }

  readonly #captured = new Map<StyleEditor, CellStyle>();
  /** Many cells share a loaded style. A document is written without a pause, so
   * one validated copy serves all of them. Streamed rows can see later edits. */
  capture(style: CellStyle | StyleEditor): CellStyle {
    if (!(style instanceof StyleEditor)) return style;
    let snapshot = this.#captured.get(style);
    if (!snapshot) {
      snapshot = style.snapshot;
      if (!this.streaming) this.#captured.set(style, snapshot);
    }
    return snapshot;
  }

  countImplicitCell(): void {
    if (this.remainingImplicitCells-- <= 0)
      throw new RangeError('Implicit style cell limit exceeded');
  }
  readonly #custom = new Map<string, number>();
  readonly #fonts: Records;
  readonly #fillIds = new WeakMap<Fill, number>();
  #fillId(fill: Fill): number {
    const known = this.#fillIds.get(fill);
    if (known !== undefined) return known;
    const id = this.#fills.add(fillXml(fill));
    this.#fillIds.set(fill, id);
    return id;
  }
  // Applications reserve these two fills. The first record of each table is
  // the one that a loaded format without its own component reports.
  readonly #fills = new Records(
    fillXml({ type: 'pattern', pattern: 'none' }),
    fillXml({ type: 'pattern', pattern: 'gray125' }),
  );
  readonly #borders = new Records(borderXml({}));
  readonly #formats = new Records(base);
  readonly #differentials: string[] = [];
  readonly #dxfIds = new Map<string, number>();
  #models?: CellStyle[];
  #dxfModels?: (CellStyle & { readonly numFmtId?: number })[];
  #dateId: number | undefined;

  /** @internal Live registry for validating worksheet fragment IDs. */
  get registeredModels(): readonly CellStyle[] {
    return this.#models ?? [];
  }

  // Streaming views expose lookups. Keep one snapshot per unique
  // style, regardless of how many rows refer to it.
  view(beforeAdd: () => void) {
    const table = this;
    const models = (this.#models ??= [defaultStyle]);
    const differentials = (this.#dxfModels ??= []);
    return Object.freeze({
      /** XML for the formats registered so far. Reading it does not finalize the writer. */
      get xml(): string {
        return table.toXml();
      },
      ...styleXmlMethods(() => table.toXml()),
      addStyleModel(model: CellStyle, type?: ValueType) {
        const style = copyStyle(model);
        beforeAdd();
        return table.indexOf(style, type === ValueType.Date);
      },
      getStyleModel(id: number): CellStyle | null {
        if (!table.useStyles) return defaultStyle;
        return Number.isInteger(id) ? (models[id] ?? null) : null;
      },
      get dateStyleId() {
        if (table.useStyles) return undefined;
        if (table.#dateId === undefined) {
          beforeAdd();
          table.indexOf(defaultStyle, true);
        }
        return table.#dateId;
      },
      addDxfStyle(model: CellStyle) {
        if (!table.useStyles) throw new TypeError('Differential styles require useStyles');
        const style = copyStyle(model);
        beforeAdd();
        return table.#registerDifferential(style, true);
      },
      getDxfStyle(id: number) {
        return Number.isInteger(id) ? differentials[id] : undefined;
      },
    });
  }
  differential(style: CellStyle): number {
    return this.#registerDifferential(style, false);
  }
  #registerDifferential(style: CellStyle, append: boolean) {
    const numFmtId = this.#formatId(style.numFmt);
    const xml = differentialXml(style, numFmtId);
    const existing = this.#dxfIds.get(xml);
    if (!append && existing !== undefined) return existing;
    const id = this.#differentials.push(xml) - 1;
    if (existing === undefined) this.#dxfIds.set(xml, id);
    if (this.#dxfModels)
      this.#dxfModels.push(
        Object.freeze({ ...copyStyle(style), ...(style.numFmt && { numFmtId }) }),
      );
    return id;
  }

  #formatId(format: string | undefined): number {
    if (!format) return 0;
    const known = builtinFormatId(format) ?? this.#custom.get(format);
    if (known !== undefined) return known;
    const id = 164 + this.#custom.size;
    this.#custom.set(format, id);
    return id;
  }

  // ExcelJS shares the master's automatic date format through the original
  // style object. Whole-style replacements detach only the affected cells.
  followerIndex(master: Cell, style: CellStyle | StyleEditor): number {
    const date =
      this.useStyles &&
      style instanceof StyleEditor &&
      style.identity === master.styleIdentity &&
      master.effectiveType === ValueType.Date;
    return this.indexOf(this.capture(style), date);
  }

  readonly #indexes = [new WeakMap<CellStyle, number>(), new WeakMap<CellStyle, number>()] as const;
  indexOf(style: CellStyle, isDate: boolean): number {
    const known = this.#indexes[isDate ? 1 : 0];
    let index = known.get(style);
    if (index === undefined) {
      index = this.#register(style, isDate);
      if (isSnapshot(style)) known.set(style, index);
    }
    return index;
  }
  #register(style: CellStyle, isDate: boolean): number {
    if (!this.useStyles && !isDate) return 0;
    const { numFmt, font, fill, alignment, border, protection } = this.useStyles ? style : {};
    const retained = this.useStyles ? retainedFormatId(style) : undefined;
    const code = numFmt || (isDate && retained === undefined ? 'mm-dd-yy' : undefined);
    const formatId = retained ?? this.#formatId(code);
    const applyNumberFormat = formatId !== 0 || numFmt === 'General';
    if (!applyNumberFormat && !font && !fill && !alignment && !border && !protection) return 0;
    const fontId = font ? this.#fonts.add(fontXml(font)) : 0;
    const fillId = fill ? this.#fillId(fill) : 0;
    const borderId = border ? this.#borders.add(borderXml(border)) : 0;
    const protect = protection ? protectionXml(protection) : '';
    const align = alignment ? alignmentXml(alignment) : '';
    // A format that turns off the fill or border of its row or column needs a
    // record of its own, or a blank cell with it would be left out.
    const flags =
      [
        applyNumberFormat ? ' applyNumberFormat="1"' : '',
        fontId ? ' applyFont="1"' : '',
        fillId ? ' applyFill="1"' : '',
        borderId ? ' applyBorder="1"' : '',
        align ? ' applyAlignment="1"' : '',
        protect ? ' applyProtection="1"' : '',
      ].join('') || (fill || border ? ' applyFill="1" applyBorder="1"' : '');
    const attrs = `numFmtId="${formatId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="0"${flags}`;
    const id = this.#formats.add(
      align || protect ? `<xf ${attrs}>${align}${protect}</xf>` : `<xf ${attrs}/>`,
    );
    if (!this.useStyles && isDate) this.#dateId = id;
    if (this.#models && this.#models[id] === undefined) {
      this.#models[id] = copyStyle(
        {
          numFmt: code,
          font,
          fill,
          alignment,
          border,
          protection,
        },
        retained,
      );
    }
    return id;
  }

  toXml(): string {
    const custom = Array.from(
      this.#custom,
      ([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
    );
    return [
      declaration,
      `<styleSheet xmlns="${spreadsheet}">`,
      custom.length ? `<numFmts count="${custom.length}">${custom.join('')}</numFmts>` : '',
      this.#fonts.xml('fonts', fontXml(this.book.defaultFont)),
      this.#fills.xml('fills'),
      this.#borders.xml('borders'),
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      this.#formats.xml('cellXfs'),
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
      `<dxfs count="${this.#differentials.length}">${this.#differentials.join('')}</dxfs>`,
      '</styleSheet>',
    ].join('');
  }
}
