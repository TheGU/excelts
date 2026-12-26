import { sheetPoints } from '../core/anchor.js';
import { captureRange } from '../core/position.js';
import type { KeptDrawing } from '../core/preserved.js';
import type { ShapeColor, ShapeLine, ShapeOptions } from '../core/shape-options.js';
import type { AddedShape } from '../core/shape.js';
import type { Font } from '../core/style.js';
import type { Worksheet } from '../core/worksheet.js';
import { fillXml } from './chart.js';
import { anchorEnds, xfrmXml } from './drawing.js';
import { escapeAttribute, escapeText } from './xml.js';

const units = 9525;
const alignments = { left: 'l', center: 'ctr', right: 'r', justify: 'just' };
const anchors = { top: 't', middle: 'ctr', bottom: 'b' };

// What Excel writes for a new text box.
const boxFill = '<a:solidFill><a:schemeClr val="lt1"/></a:solidFill>';
const boxLineColor =
  '<a:solidFill><a:schemeClr val="lt1"><a:shade val="50000"/></a:schemeClr></a:solidFill>';
const none = '<a:scrgbClr r="0" g="0" b="0"/>';
const boxStyle = `<xdr:style><a:lnRef idx="0">${none}</a:lnRef><a:fillRef idx="0">${none}</a:fillRef><a:effectRef idx="0">${none}</a:effectRef><a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef></xdr:style>`;
// A new shape follows the theme: accent 1 with white text.
const accent = '<a:schemeClr val="accent1"/>';
const shapeStyle = `<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1">${accent}</a:fillRef><a:effectRef idx="0">${accent}</a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>`;

const colorXml = (color: ShapeColor | undefined) => (color ? fillXml(color) : '');

function fill({ fill, textBox }: ShapeOptions): string {
  if (fill === null) return '<a:noFill/>';
  return fill ? fillXml(fill) : textBox ? boxFill : '';
}
function outline({ line, textBox }: ShapeOptions): string {
  const form = textBox ? ` w="${units}" cmpd="sng"` : '';
  if (line === null) return `<a:ln${form}><a:noFill/></a:ln>`;
  if (!line && !textBox) return '';
  const { color, width, style }: ShapeLine = line ?? {};
  const points = width === undefined ? undefined : Math.round(width * 12700);
  const w = points ?? (textBox ? units : undefined);
  const paint = color ? fillXml(color) : textBox ? boxLineColor : '';
  const dash = style ? `<a:prstDash val="${style}"/>` : '';
  return `<a:ln${w === undefined ? '' : ` w="${w}"`}${textBox ? ' cmpd="sng"' : ''}>${paint}${dash}</a:ln>`;
}

/** The properties of a run. `tag` is rPr, or endParaRPr for an empty paragraph. */
function runProperties(tag: string, font: Font): string {
  const { size = 11, bold, italic, underline, strike, vertAlign, color, name } = font;
  const double = underline === 'double' || underline === 'doubleAccounting';
  const attributes = [
    `lang="en-US" sz="${Math.round(size * 100)}"`,
    bold ? 'b="1"' : '',
    italic ? 'i="1"' : '',
    underline && underline !== 'none' ? `u="${double ? 'dbl' : 'sng'}"` : '',
    strike ? 'strike="sngStrike"' : '',
    vertAlign ? `baseline="${vertAlign === 'superscript' ? 30000 : -25000}"` : '',
  ]
    .filter(Boolean)
    .join(' ');
  // A drawing has no indexed or automatic colors.
  const paint =
    color && (color.argb !== undefined || color.theme !== undefined) ? color : undefined;
  const face = name ? escapeAttribute(name) : '';
  const inside =
    colorXml(paint) + (face && `<a:latin typeface="${face}"/><a:cs typeface="${face}"/>`);
  return inside ? `<a:${tag} ${attributes}>${inside}</a:${tag}>` : `<a:${tag} ${attributes}/>`;
}

function body({ text = '', font = {}, align = {} }: ShapeOptions): string {
  const runs = typeof text === 'string' ? [{ text }] : text.richText;
  const paragraphs: string[][] = [[]];
  for (const run of runs) {
    const own = 'font' in run && run.font ? { ...font, ...run.font } : font;
    run.text.split(/\r\n|\r|\n/).forEach((line, i) => {
      if (i) paragraphs.push([]);
      if (line)
        paragraphs
          .at(-1)!
          .push(`<a:r>${runProperties('rPr', own)}<a:t>${escapeText(line)}</a:t></a:r>`);
    });
  }
  const { horizontal, vertical = 'top' } = align;
  const start = horizontal ? `<a:pPr algn="${alignments[horizontal]}"/>` : '';
  const content = paragraphs.map(
    (items) => `<a:p>${start}${items.join('') || runProperties('endParaRPr', font)}</a:p>`,
  );
  return `<xdr:txBody><a:bodyPr wrap="square" rtlCol="0" anchor="${anchors[vertical]}"/><a:lstStyle/>${content.join('')}</xdr:txBody>`;
}

/** Writes new shapes as kept drawings. One export measures each sheet once. */
export function shapeWriter() {
  const measured = new WeakMap<Worksheet, ReturnType<typeof sheetPoints>>();
  return (
    { type, options, range }: AddedShape,
    sheet: Worksheet,
    id: number,
  ): Pick<KeptDrawing, 'xml' | 'relationships'> => {
    captureRange(range, sheet, 'shape');
    let points = measured.get(sheet);
    if (!points) measured.set(sheet, (points = sheetPoints(sheet)));
    const { tl, br, ext } = range;
    const [open, close] = anchorEnds(sheet, range);
    const start = points(tl);
    const end = br && points(br);
    const xfrm = xfrmXml(
      Math.round((options.rotation ?? 0) * 60000) % 21600000,
      start,
      end ? Math.max(0, end.x - start.x) : Math.round(ext!.width * units),
      end ? Math.max(0, end.y - start.y) : Math.round(ext!.height * units),
    );
    const { textBox, altText, text } = options;
    const descr = altText ? ` descr="${escapeAttribute(altText)}"` : '';
    const name = `${textBox ? 'TextBox' : 'Shape'} ${id}`;
    return {
      xml: [
        `${open}<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"${descr}/><xdr:cNvSpPr${textBox ? ' txBox="1"' : ''}/></xdr:nvSpPr>` +
          `<xdr:spPr>${xfrm}<a:prstGeom prst="${type}"><a:avLst/></a:prstGeom>${fill(options)}${outline(options)}</xdr:spPr>` +
          (textBox ? boxStyle : shapeStyle) +
          (textBox || text !== undefined ? body(options) : '') +
          `</xdr:sp>${close}`,
      ],
      relationships: [],
    };
  };
}
