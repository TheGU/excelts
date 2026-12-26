import { farCorner, sheetPoints, type IAnchor } from '../core/anchor.js';
import {
  captureImageRange,
  placement,
  type ImagePart,
  type ImagePlacement,
  type ImagePosition,
} from '../core/image.js';
import type { ObjectRange } from '../core/position.js';
import type { Worksheet } from '../core/worksheet.js';
import type { KeptAnchors } from './kept-writer.js';
import {
  declaration,
  drawingMain,
  drawingNs,
  officeRels,
  escapeAttribute,
  decodeText,
} from './xml.js';
import { invalid, optional } from './reader/budget.js';
import { child, type XmlNode } from './reader/node.js';
import type { Relationships } from './reader/package.js';

const units = 9525;

type Corner = Pick<IAnchor, 'nativeCol' | 'nativeColOff' | 'nativeRow' | 'nativeRowOff'>;

export function anchorXml(name: 'from' | 'to', anchor: Corner, prefix = 'xdr'): string {
  const { nativeCol, nativeColOff, nativeRow, nativeRowOff } = anchor;
  const p = prefix && prefix + ':';
  return `<${p}${name}><${p}col>${nativeCol}</${p}col><${p}colOff>${nativeColOff}</${p}colOff><${p}row>${nativeRow}</${p}row><${p}rowOff>${nativeRowOff}</${p}rowOff></${p}${name}>`;
}
/** The markup before and after an object that lies in this range of the sheet. */
export function anchorEnds(
  worksheet: Worksheet,
  { tl, br, ext, editAs }: ObjectRange,
): [start: string, end: string] {
  const cx = ext && Math.round(ext.width * units),
    cy = ext && Math.round(ext.height * units);
  // Excel honors editAs only between two corners, so a sized object that
  // asks for another behavior needs the corner its size reaches.
  const to = br ?? (editAs === 'oneCell' ? undefined : farCorner(worksheet, tl, cx!, cy!));
  const kind = to ? 'twoCellAnchor' : 'oneCellAnchor';
  const size = to ? anchorXml('to', to) : `<xdr:ext cx="${cx}" cy="${cy}"/>`;
  return [
    `<xdr:${kind}${to ? ` editAs="${editAs}"` : ''}>${anchorXml('from', tl)}${size}`,
    `<xdr:clientData/></xdr:${kind}>`,
  ];
}
// The anchor covers the object after the nearest quarter turn, as Excel
// stores it. The transform states the upright size around the same center.
export function xfrmXml(
  turn: number,
  start: { x: number; y: number },
  width: number,
  height: number,
): string {
  const half = turn % 10800000;
  const swapped = half >= 2700000 && half < 8100000;
  const [cx, cy] = swapped ? [height, width] : [width, height];
  const x = Math.round(start.x + (width - cx) / 2),
    y = Math.round(start.y + (height - cy) / 2);
  return `<a:xfrm${turn ? ` rot="${turn}"` : ''}><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`;
}
export function drawingXml(
  images: readonly ImagePlacement[],
  media: readonly ImagePart[],
  relationships: string[],
  kept?: KeptAnchors,
): string {
  const refs = new Map<number, string>();
  let points: ReturnType<typeof sheetPoints> | undefined;
  const anchors = images.map(({ imageId, range, worksheet }, index) => {
    let ref = refs.get(imageId);
    if (!ref) {
      const image = media[imageId] ?? invalid();
      ref = 'rId' + (relationships.length + 1);
      refs.set(imageId, ref);
      relationships.push(
        `<Relationship Id="${ref}" Type="${officeRels}/image" Target="../media/${image.name}.${image.extension}"/>`,
      );
    }
    const place = captureImageRange(range, worksheet);
    const { tl, br, ext, hyperlinks, rotation, altText } = place;
    const [open, close] = anchorEnds(worksheet, place);
    const descr = altText ? ` descr="${escapeAttribute(altText)}"` : '';
    // Rotation is in 60000ths of a degree.
    const turn = Math.round((rotation ?? 0) * 60000) % 21600000;
    let xfrm = '';
    if (turn) {
      points ??= sheetPoints(worksheet);
      const start = points(tl);
      const end = br && points(br);
      xfrm = xfrmXml(
        turn,
        start,
        end ? Math.max(0, end.x - start.x) : Math.round(ext!.width * units),
        end ? Math.max(0, end.y - start.y) : Math.round(ext!.height * units),
      );
    }
    let link = '';
    if (hyperlinks) {
      const id = 'rId' + (relationships.length + 1);
      const tip =
        hyperlinks.tooltip === undefined ? '' : ` tooltip="${escapeAttribute(hyperlinks.tooltip)}"`;
      const target = hyperlinks.hyperlink
        .replaceAll('&', '&amp;')
        .replaceAll('"', '&quot;')
        .replaceAll('<', '&lt;')
        .replaceAll('>', '&gt;');
      relationships.push(
        `<Relationship Id="${id}" Type="${officeRels}/hyperlink" Target="${target}" TargetMode="External"/>`,
      );
      link = `<a:hlinkClick r:id="${id}"${tip}/>`;
    }
    return [
      open,
      `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${kept?.ids[index] ?? index + 1}" name="Picture ${index + 1}"${descr}>${link}</xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`,
      `<xdr:blipFill><a:blip r:embed="${ref}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`,
      `<xdr:spPr>${xfrm}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>`,
      close,
    ].join('');
  });
  return `${declaration}<xdr:wsDr xmlns:xdr="${drawingNs}" xmlns:a="${drawingMain}" xmlns:r="${officeRels}">${kept?.combine(anchors) ?? anchors.join('')}</xdr:wsDr>`;
}

export function native(node: XmlNode) {
  // Producers can omit an offset or place a corner outside the sheet.
  const value = (key: string) =>
    Math.max(0, Number.parseInt(child(node, key)?.text ?? '', 10) || 0);
  return {
    nativeCol: value('col'),
    nativeColOff: value('colOff'),
    nativeRow: value('row'),
    nativeRowOff: value('rowOff'),
  };
}

export function readDrawing(
  sheet: Worksheet,
  root: XmlNode,
  rels: Relationships,
  images: ReadonlyMap<string, number>,
): ImagePlacement[] {
  // Only a picture anchored to cells has a model. ExcelJS skips other shapes too.
  // Like ExcelJS, find anchors inside wrappers such as alternate content.
  return descendants(root, anchors).flatMap(
    (node) => optional(() => readAnchor(sheet, node, rels, images)) ?? [],
  );
}

const anchors = ['oneCellAnchor', 'twoCellAnchor'];

export function isAnchor({ uri, name }: XmlNode): boolean {
  return uri === drawingNs && anchors.includes(name);
}

// The outermost matching elements, in document order.
export function descendants(node: XmlNode, names: readonly string[]): XmlNode[] {
  return node.children.flatMap((item) =>
    item.uri === drawingNs && names.includes(item.name) ? [item] : descendants(item, names),
  );
}

function readAnchor(
  sheet: Worksheet,
  node: XmlNode,
  rels: Relationships,
  images: ReadonlyMap<string, number>,
): ImagePlacement {
  // A group or alternate content can hold several pictures. ExcelJS keeps the
  // last one. Pass over any that has no usable image.
  const pictures = descendants(node, ['pic']).map((pic) => {
    const fill = child(pic, 'blipFill');
    const blip = fill?.children.find((n) => n.uri === drawingMain && n.name === 'blip');
    const image = rels.get(blip?.attrs['r:embed'] ?? '');
    return { pic, imageId: images.get(image?.kind === 'image' ? image.target : '') };
  });
  const found = pictures.findLast(({ imageId }) => imageId !== undefined) ?? invalid();
  const { pic } = found;
  const imageId = found.imageId!;
  const tl = native(child(node, 'from') ?? invalid());
  const editAs = (node.attrs.editAs ??
    (node.name === 'oneCellAnchor' ? 'oneCell' : 'twoCell')) as NonNullable<
    ImagePosition['editAs']
  >;
  const props = child(pic, 'nvPicPr');
  const identity = props && child(props, 'cNvPr');
  const shape = child(pic, 'spPr');
  const xfrm = shape?.children.find((n) => n.uri === drawingMain && n.name === 'xfrm');
  const rotation = Number(xfrm?.attrs.rot) / 60000;
  const descr = identity?.attrs.descr;
  const look = {
    ...(Number.isFinite(rotation) && rotation !== 0 && { rotation }),
    ...(descr && { altText: decodeText(descr) }),
  };
  const corner = child(node, 'to');
  const { cx, cy } = child(node, 'ext')?.attrs ?? {};
  const position =
    node.name === 'twoCellAnchor'
      ? { tl, editAs, ...look, br: native(corner ?? invalid()) }
      : { tl, editAs, ...look, ext: { width: Number(cx) / units, height: Number(cy) / units } };
  const link = identity?.children.find((n) => n.uri === drawingMain && n.name === 'hlinkClick');
  const target = rels.get(link?.attrs['r:id'] ?? '');
  if (link && target?.kind === 'hyperlink') {
    const { tooltip } = link.attrs;
    const hyperlinks = {
      hyperlink: target.target,
      ...(tooltip !== undefined && { tooltip: decodeText(tooltip) }),
    };
    // A picture remains useful without a link the model rejects.
    const linked = optional(() => placement(sheet, imageId, { ...position, hyperlinks }));
    if (linked) return linked;
  }
  return placement(sheet, imageId, position);
}
