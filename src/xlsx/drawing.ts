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
import { invalid, optional } from './reader/budget.js';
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
  return root.children.flatMap(
    (node) => optional(() => readAnchor(sheet, node, rels, images)) ?? [],
  );
}

function readAnchor(
  sheet: Worksheet,
  node: XmlNode,
  rels: Relationships,
  images: ReadonlyMap<string, number>,
): ImagePlacement {
  if (node.uri !== drawingNs || !['oneCellAnchor', 'twoCellAnchor'].includes(node.name)) invalid();
  const pic = child(node, 'pic') ?? invalid();
  const fill = child(pic, 'blipFill') ?? invalid();
  const blip = fill.children.find((n) => n.uri === main && n.name === 'blip');
  const image = rels.get(blip?.attrs['r:embed'] ?? '');
  const imageId = images.get(image?.kind === 'image' ? image.target : '') ?? invalid();
  const tl = native(child(node, 'from') ?? invalid());
  const editAs = (node.attrs.editAs ??
    (node.name === 'oneCellAnchor' ? 'oneCell' : 'twoCell')) as NonNullable<
    ImagePosition['editAs']
  >;
  const corner = child(node, 'to');
  const { cx, cy } = child(node, 'ext')?.attrs ?? {};
  const position =
    node.name === 'twoCellAnchor'
      ? { tl, editAs, br: native(corner ?? invalid()) }
      : { tl, editAs, ext: { width: Number(cx) / units, height: Number(cy) / units } };
  const props = child(pic, 'nvPicPr');
  const link =
    props && child(props, 'cNvPr')?.children.find((n) => n.uri === main && n.name === 'hlinkClick');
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
