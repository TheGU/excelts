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
  formatDetails,
  type CellStyle,
  type Font,
  type Fill,
} from '../core/style.js';
import type { Cell } from '../core/cell.js';
import { decodeStyleModel } from '../core/cell-model.js';
import { StyleEditor } from '../core/field-editor.js';
import type { ModelDetails } from '../workbook-model.js';
import { cellStyleXml, ordinary, type NamedCellStyle } from './cell-styles.js';
import { ValueType } from '../core/enums.js';
import { declaration, escapeAttribute, spreadsheet } from './xml.js';

function fontXml(font: Font): string {
  return `<font>${fontProperties(font)}</font>`;
}

function indexCaches() {
  return {
    text: new WeakMap<CellStyle, number>(),
    date: new WeakMap<CellStyle, number>(),
    other: new WeakMap<CellStyle, number>(),
  };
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
// What a cell format is compared with: the component IDs and the last two as XML.
interface FormatParts {
  readonly formatId: number;
  readonly fontId: number;
  readonly fillId: number;
  readonly borderId: number;
  readonly align: string;
  readonly protect: string;
}
interface StyleOwner {
  readonly defaultFont: Font;
  readonly stylesForExport: Pick<ModelDetails, 'cellStyles' | 'indexedColors'>;
}
const newWorkbook: StyleOwner = { defaultFont: newWorkbookFont, stylesForExport: {} };

/** A cell style applies its components unless it says otherwise. */
function styleXf(
  { style, parts }: { style: CellStyle; parts: FormatParts },
  index: number,
): string {
  const { formatId, fontId, fillId, borderId, align, protect } = parts;
  const { numFmt, font, fill, border, alignment, protection } = style;
  const attrs =
    `numFmtId="${formatId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}"` +
    (numFmt === undefined && !formatId ? ' applyNumberFormat="0"' : '') +
    // Normal always has the default font.
    (font || !index ? '' : ' applyFont="0"') +
    (fill ? '' : ' applyFill="0"') +
    (border ? '' : ' applyBorder="0"') +
    (alignment ? '' : ' applyAlignment="0"') +
    (protection ? '' : ' applyProtection="0"');
  return align || protect ? `<xf ${attrs}>${align}${protect}</xf>` : `<xf ${attrs}/>`;
}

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
    private readonly book = newWorkbook,
    private readonly streaming = false,
    private readonly linkStyle = false,
  ) {
    // A streaming writer can choose its default font after writing rows. Until
    // then a cell with the same font needs a record of its own.
    this.#fonts = new Records(streaming ? '' : fontXml(book.defaultFont));
    // Register the components of the cell styles first, so that a second save
    // assigns the same IDs.
    const { cellStyles } = book.stylesForExport;
    this.#cellStyles = ((useStyles && cellStyles) || [ordinary]).map((entry, index) => {
      const style = decodeStyleModel(entry.style);
      const formatId = formatDetails(style).numFmtId ?? this.#formatId(style.numFmt);
      // An empty record stands for the defaults, as if the file had none.
      const { protection, ...rest } = style;
      const locks = protection && Object.keys(protection).length ? { protection } : {};
      const parts = this.#parts({ ...rest, ...locks }, formatId);
      this.#styleIds.set(entry.name.toLowerCase(), index);
      return { entry, style, parts };
    });
  }
  // Stands for the link font of a streaming writer, whose default font can
  // still change. toXml replaces it.
  #pendingLinkFont: number | undefined;
  #link: { xfId: number; fontId: number; font: Font } | undefined;
  #linkFont(): Font {
    return { ...this.book.defaultFont, color: { theme: 10 }, underline: true };
  }
  /** The built-in Hyperlink style. The one of a loaded file stays as it is. */
  #hyperlink() {
    if (this.#link) return this.#link;
    let xfId = this.#cellStyles.findIndex(({ entry }) => entry.builtinId === 8);
    if (xfId < 0) xfId = this.#styleIds.get('hyperlink') ?? -1;
    const loaded = this.#cellStyles[xfId];
    if (loaded?.style.font)
      return (this.#link = { xfId, fontId: loaded.parts.fontId, font: loaded.style.font });
    const font = this.#linkFont();
    const fontId = this.streaming
      ? (this.#pendingLinkFont = this.#fonts.add('<link/>'))
      : this.#fonts.add(fontXml(font));
    if (!loaded) {
      xfId = this.#cellStyles.length;
      const entry = { name: 'Hyperlink', builtinId: 8 };
      const parts = { ...this.#parts({}, 0), fontId };
      this.#cellStyles.push({ entry: { ...entry, style: { font } }, style: { font }, parts });
      this.#styleIds.set('hyperlink', xfId);
    }
    return (this.#link = { xfId, fontId, font });
  }
  readonly #cellStyles: { entry: NamedCellStyle; style: CellStyle; parts: FormatParts }[];
  readonly #styleIds = new Map<string, number>();
  #parts({ font, fill, border, alignment, protection }: CellStyle, formatId: number): FormatParts {
    return {
      formatId,
      fontId: font ? this.#fonts.add(fontXml(font)) : 0,
      fillId: fill ? this.#fillId(fill) : 0,
      borderId: border ? this.#borders.add(borderXml(border)) : 0,
      align: alignment ? alignmentXml(alignment) : '',
      protect: protection ? protectionXml(protection) : '',
    };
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
  /** The format inside a conditional rule of the extension block. */
  ownDifferential(style: CellStyle): string {
    return differentialXml(style, this.#formatId(style.numFmt), 'x14:dxf');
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

  numberFormat(code: string): number {
    return this.#formatId(code);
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

  readonly #indexes = indexCaches();
  readonly #linkIndexes = indexCaches();
  /** Only text and blank cells keep a quote prefix. It would turn a formula into text. */
  indexOf(style: CellStyle, isDate: boolean, isText = !isDate, linked = false): number {
    const link = linked && this.linkStyle && this.useStyles && !style.font;
    const indexes = link ? this.#linkIndexes : this.#indexes;
    const known = indexes[isDate ? 'date' : isText ? 'text' : 'other'];
    let index = known.get(style);
    if (index === undefined) {
      index = this.#register(this.useStyles ? style : defaultStyle, isDate, isText, link);
      if (isSnapshot(style)) known.set(style, index);
    }
    return index;
  }
  #register(style: CellStyle, isDate: boolean, isText: boolean, link: boolean): number {
    if (!this.useStyles && !isDate) return 0;
    const hyperlink = link ? this.#hyperlink() : undefined;
    const font = hyperlink?.font ?? style.font;
    const { numFmt, fill, alignment, border, protection } = style;
    const details = formatDetails(style);
    const retained = details.numFmtId;
    const quoted = isText && details.quotePrefix;
    const xfId =
      hyperlink?.xfId ??
      ((details.cellStyle && this.#styleIds.get(details.cellStyle.toLowerCase())) || 0);
    const code = numFmt || (isDate && retained === undefined ? 'mm-dd-yy' : undefined);
    const formatId = retained ?? this.#formatId(code);
    const explicit = formatId !== 0 || numFmt === 'General';
    if (!explicit && !font && !fill && !alignment && !border && !protection && !quoted && !xfId)
      return 0;
    const parts = this.#parts(style, formatId);
    const named = this.#cellStyles[xfId]!.parts;
    const { fillId, borderId, align, protect } = parts;
    const fontId = hyperlink?.fontId ?? parts.fontId;
    const flags = [
      formatId !== named.formatId || numFmt === 'General' ? ' applyNumberFormat="1"' : '',
      fontId !== named.fontId ? ' applyFont="1"' : '',
      fillId !== named.fillId ? ' applyFill="1"' : '',
      borderId !== named.borderId ? ' applyBorder="1"' : '',
      align !== named.align ? ' applyAlignment="1"' : '',
      protect !== named.protect ? ' applyProtection="1"' : '',
    ].join('');
    const quote = quoted ? ' quotePrefix="1"' : '';
    const attrs = `numFmtId="${formatId}" fontId="${fontId}" fillId="${fillId}" borderId="${borderId}" xfId="${xfId}"${quote}${flags}`;
    let xml = align || protect ? `<xf ${attrs}>${align}${protect}</xf>` : `<xf ${attrs}/>`;
    // A format that turns off the fill or border of its row or column needs a
    // record of its own, or a blank cell with it would be left out.
    if (xml === base && (fill || border)) xml = `<xf ${attrs} applyFill="1" applyBorder="1"/>`;
    const id = this.#formats.add(xml);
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
        details,
      );
    }
    return id;
  }

  toXml(): string {
    const custom = Array.from(
      this.#custom,
      ([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
    );
    const styles = this.#cellStyles;
    const names = styles.map(({ entry }, index) => cellStyleXml(entry, index));
    const { indexedColors } = this.book.stylesForExport;
    const palette = indexedColors?.length
      ? indexedColors.map((argb) => `<rgbColor rgb="${argb}"/>`)
      : undefined;
    let fonts = this.#fonts.xml('fonts', fontXml(this.book.defaultFont));
    if (this.#pendingLinkFont !== undefined)
      fonts = fonts.replace('<link/>', () => fontXml(this.#linkFont()));
    return [
      declaration,
      `<styleSheet xmlns="${spreadsheet}">`,
      custom.length ? `<numFmts count="${custom.length}">${custom.join('')}</numFmts>` : '',
      fonts,
      this.#fills.xml('fills'),
      this.#borders.xml('borders'),
      `<cellStyleXfs count="${styles.length}">${styles.map(styleXf).join('')}</cellStyleXfs>`,
      this.#formats.xml('cellXfs'),
      `<cellStyles count="${styles.length}">${names.join('')}</cellStyles>`,
      `<dxfs count="${this.#differentials.length}">${this.#differentials.join('')}</dxfs>`,
      palette ? `<colors><indexedColors>${palette.join('')}</indexedColors></colors>` : '',
      '</styleSheet>',
    ].join('');
  }
}
