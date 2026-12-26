import { checkedKeptShape } from '../../core/shape.js';
import {
  horizontalAligns,
  lineStyles,
  verticalAligns,
  type ShapeLine,
  type ShapeType,
} from '../../core/shape-options.js';
import { shapeTypes } from '../../core/shape-types.js';
import type { KeptPlace } from '../../core/drawn-object.js';
import type { KeptShape, KeptXml } from '../../core/preserved.js';
import type { Color, Font } from '../../core/style.js';
import type { RichText } from '../../core/value.js';
import { decodeText, drawingMain, drawingNs } from '../xml.js';
import { optional } from './budget.js';
import type { XmlNode } from './node.js';

// Fits a shape color and a font color.
type ReadColor = Pick<Color, 'argb' | 'theme' | 'tint'>;
const themes = 'lt1 dk1 lt2 dk2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink';
const aliases: Readonly<Record<string, string>> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
};

const part = (node: XmlNode | undefined, name: string, uri = drawingMain) =>
  node?.children.find((item) => item.uri === uri && item.name === name);
const inDrawing = (node: XmlNode | undefined, name: string) => part(node, name, drawingNs);

/** A color with at most a change of lightness. Others have no setting. */
function color(fill: XmlNode | undefined): ReadColor | undefined {
  const node = fill?.children[0];
  const value = node?.attrs.val;
  if (!node || node.uri !== drawingMain || !value) return undefined;
  const theme = themes.split(' ').indexOf(aliases[value] ?? value);
  const base =
    node.name === 'srgbClr' && /^[\da-f]{6}$/i.test(value)
      ? { argb: 'FF' + value.toUpperCase() }
      : node.name === 'schemeClr' && theme >= 0
        ? { theme }
        : undefined;
  if (!base || !node.children.length) return base;
  if (node.children.some(({ name }) => name !== 'lumMod' && name !== 'lumOff')) return undefined;
  const share = (name: string) => Number(part(node, name)?.attrs.val) / 100000;
  const tint = share('lumOff') || share('lumMod') - 1;
  return Number.isFinite(tint) ? { ...base, tint: Math.round(tint * 100000) / 100000 } : base;
}

/** null for none, undefined if the style of the shape decides or the fill has no setting. */
function fill(properties: XmlNode | undefined): ReadColor | null | undefined {
  return part(properties, 'noFill') ? null : color(part(properties, 'solidFill'));
}

function outline(node: XmlNode | undefined): ShapeLine | null | undefined {
  if (!node) return undefined;
  if (part(node, 'noFill')) return null;
  const paint = color(part(node, 'solidFill'));
  const width = node.attrs.w === undefined ? NaN : Number(node.attrs.w) / 12700;
  const dash = part(node, 'prstDash')?.attrs.val;
  const style = lineStyles.find((item) => item === dash);
  const line = {
    ...(paint && { color: paint }),
    ...(width >= 0 && width <= 1584 && { width }),
    ...(style && { style }),
  };
  return Object.keys(line).length ? line : undefined;
}

function font(properties: XmlNode | undefined): Font {
  if (!properties) return {};
  const { sz, b, i, u, strike, baseline } = properties.attrs;
  const size = Number(sz) / 100;
  const paint = color(part(properties, 'solidFill'));
  const face = part(properties, 'latin')?.attrs.typeface;
  const on = (value: string | undefined) => value === '1' || value === 'true';
  return {
    // A name that starts with + stands for a font of the theme.
    ...(face && !face.startsWith('+') && { name: face }),
    ...(size >= 1 && size <= 409 && { size }),
    ...(on(b) && { bold: true }),
    ...(on(i) && { italic: true }),
    ...(u && u !== 'none' && { underline: u === 'dbl' ? ('double' as const) : true }),
    ...(strike && strike !== 'noStrike' && { strike: true }),
    ...(Number(baseline) > 0 && { vertAlign: 'superscript' as const }),
    ...(Number(baseline) < 0 && { vertAlign: 'subscript' as const }),
    ...(paint && { color: paint }),
  };
}

/** One text if all runs look alike, and rich text otherwise. */
function content(body: XmlNode): { text?: string | { richText: RichText[] }; font?: Font } {
  const runs: { text: string; font: Font }[] = [];
  // Breaks that have no run before them yet.
  let pending = '';
  const add = (text: string, look: Font) => {
    runs.push({ text: pending + text, font: look });
    pending = '';
  };
  const breakLine = () => {
    const last = runs.at(-1);
    if (last && !pending) last.text += '\n';
    else pending += '\n';
  };
  const paragraphs = body.children.filter(({ uri, name }) => uri === drawingMain && name === 'p');
  for (const [index, paragraph] of paragraphs.entries()) {
    if (index) breakLine();
    for (const item of paragraph.children) {
      if (item.uri !== drawingMain) continue;
      if (item.name === 'br') breakLine();
      if (item.name !== 'r' && item.name !== 'fld') continue;
      const text = decodeText(part(item, 't')?.text ?? '');
      if (text) add(text, font(part(item, 'rPr')));
    }
  }
  if (pending && runs.length) runs.at(-1)!.text += pending;
  else if (pending) add('', {});
  if (!runs.length) return {};
  const first = JSON.stringify(runs[0]!.font);
  if (runs.some((run) => JSON.stringify(run.font) !== first))
    return {
      text: {
        richText: runs.map(({ text, font: look }) =>
          Object.keys(look).length ? { text, font: look } : { text },
        ),
      },
    };
  const look = runs[0]!.font;
  return {
    text: runs.map(({ text }) => text).join(''),
    ...(Object.keys(look).length && { font: look }),
  };
}

function alignment(body: XmlNode) {
  const algn = part(part(body, 'p'), 'pPr')?.attrs.algn;
  const anchor = part(body, 'bodyPr')?.attrs.anchor;
  const horizontal = horizontalAligns[['l', 'ctr', 'r', 'just'].indexOf(algn ?? '')];
  const vertical = verticalAligns[['t', 'ctr', 'b'].indexOf(anchor ?? '')];
  return horizontal || vertical
    ? { ...(horizontal && { horizontal }), ...(vertical && { vertical }) }
    : undefined;
}

function options(shape: XmlNode) {
  const names = inDrawing(shape, 'nvSpPr');
  const properties = inDrawing(shape, 'spPr');
  const body = inDrawing(shape, 'txBody');
  const preset = part(properties, 'prstGeom')?.attrs.prst;
  const type: ShapeType | 'other' = shapeTypes.find((item) => item === preset) ?? 'other';
  const box = inDrawing(names, 'cNvSpPr')?.attrs.txBox;
  const descr = inDrawing(names, 'cNvPr')?.attrs.descr;
  const turn = Number(part(properties, 'xfrm')?.attrs.rot) / 60000;
  const paint = fill(properties);
  const line = outline(part(properties, 'ln'));
  const align = body && alignment(body);
  return {
    type,
    ...((box === '1' || box === 'true') && { textBox: true }),
    ...(body && content(body)),
    ...(paint !== undefined && { fill: paint }),
    ...(line !== undefined && { line }),
    ...(align && { align }),
    ...(descr && { altText: decodeText(descr) }),
    ...(Number.isFinite(turn) && turn !== 0 && { rotation: turn }),
  };
}

/** What a shape that lies directly in an anchor shows, or undefined if it cannot be listed. */
export function readShape(
  objects: readonly XmlNode[],
  place: KeptPlace,
  xml: KeptXml,
): KeptShape | undefined {
  const shape = objects.find((node) => node.uri === drawingNs && node.name === 'sp');
  return shape && optional(() => checkedKeptShape({ ...place, options: options(shape) }, xml));
}
