import type { Anchor } from '../core/anchor.js';
import {
  captureImageRange,
  placement,
  type ImagePart,
  type ImagePlacement,
  type ImagePosition,
} from '../core/image.js';
import type { Worksheet } from '../core/worksheet.js';
import { declaration, officeRels, escapeAttribute, decodeText } from './xml.js';
import { invalid } from './reader/budget.js';
import { child, type XmlNode } from './reader/node.js';
import type { Relationships } from './reader/package.js';

export const drawingNs = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const main = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const units = 9525;

function anchorXml(name: 'from' | 'to', anchor: Anchor): string {
  const { nativeCol, nativeColOff, nativeRow, nativeRowOff } = anchor;
  return `<xdr:${name}><xdr:col>${nativeCol}</xdr:col><xdr:colOff>${nativeColOff}</xdr:colOff><xdr:row>${nativeRow}</xdr:row><xdr:rowOff>${nativeRowOff}</xdr:rowOff></xdr:${name}>`;
}
export function drawingXml(
  images: ImagePlacement[],
  media: readonly ImagePart[],
  relationships: string[],
): string {
  const refs = new Map<number, string>();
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
    const { tl, br, ext, editAs, hyperlinks } = captureImageRange(range, worksheet);
    const kind = br ? 'twoCellAnchor' : 'oneCellAnchor';
    const size = br
      ? anchorXml('to', br)
      : `<xdr:ext cx="${Math.round(ext!.width * units)}" cy="${Math.round(ext!.height * units)}"/>`;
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
      // ExcelJS also records the mode of a sized picture, which Excel accepts.
      `<xdr:${kind}${br || editAs !== 'oneCell' ? ` editAs="${editAs}"` : ''}>`,
      anchorXml('from', tl),
      size,
      `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${index + 1}" name="Picture ${index + 1}">${link}</xdr:cNvPr><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>`,
      `<xdr:blipFill><a:blip r:embed="${ref}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`,
      '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>',
      `<xdr:clientData/></xdr:${kind}>`,
    ].join('');
  });
  return `${declaration}<xdr:wsDr xmlns:xdr="${drawingNs}" xmlns:a="${main}" xmlns:r="${officeRels}">${anchors.join('')}</xdr:wsDr>`;
}

function native(node: XmlNode) {
  const value = (key: string) => {
    const text = child(node, key)?.text ?? invalid();
    if (!/^\d+$/.test(text)) invalid();
    return Number(text);
  };
  return {
    nativeCol: value('col'),
    nativeColOff: value('colOff'),
    nativeRow: value('row'),
    nativeRowOff: value('rowOff'),
  };
}
export function imageRef(
  rels: Relationships,
  images: ReadonlyMap<string, number>,
  id: string | undefined,
): number {
  const rel = rels.get(id ?? invalid('PACKAGE'));
  if (!rel || rel.kind !== 'image') invalid('PACKAGE');
  return images.get(rel.target) ?? invalid('PACKAGE');
}
export function readDrawing(
  sheet: Worksheet,
  root: XmlNode,
  rels: Relationships,
  images: ReadonlyMap<string, number>,
): ImagePlacement[] {
  return root.children.map((node) => {
    if (node.uri !== drawingNs || !['oneCellAnchor', 'twoCellAnchor'].includes(node.name))
      invalid('UNSUPPORTED');
    const pic = child(node, 'pic') ?? invalid('UNSUPPORTED');
    const fill = child(pic, 'blipFill') ?? invalid();
    const blip = fill.children.find((n) => n.uri === main && n.name === 'blip') ?? invalid();
    if (blip.attrs['r:link']) invalid('UNSUPPORTED');
    const imageId = imageRef(rels, images, blip.attrs['r:embed']);
    const tl = native(child(node, 'from') ?? invalid());
    const editAs = (node.attrs.editAs ??
      (node.name === 'oneCellAnchor' ? 'oneCell' : 'twoCell')) as NonNullable<
      ImagePosition['editAs']
    >;
    const props = child(pic, 'nvPicPr');
    const link =
      props &&
      child(props, 'cNvPr')?.children.find((n) => n.uri === main && n.name === 'hlinkClick');
    let hyperlinks;
    if (link) {
      const rel = rels.get(link.attrs['r:id'] ?? invalid('PACKAGE'));
      if (!rel || rel.kind !== 'hyperlink') invalid('PACKAGE');
      hyperlinks = {
        hyperlink: rel.target,
        ...(link.attrs.tooltip !== undefined && { tooltip: decodeText(link.attrs.tooltip) }),
      };
    }
    const common = { tl, editAs, ...(hyperlinks && { hyperlinks }) };
    if (node.name === 'twoCellAnchor')
      return placement(sheet, imageId, { ...common, br: native(child(node, 'to') ?? invalid()) });
    const { cx, cy } = (child(node, 'ext') ?? invalid()).attrs;
    return placement(sheet, imageId, {
      ...common,
      ext: { width: Number(cx) / units, height: Number(cy) / units },
    });
  });
}
