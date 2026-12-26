import {
  captureHeaderFooter,
  headerFields,
  withoutForeignPictures,
  type HeaderFooter,
} from '../core/header-footer.js';
import {
  headerSides,
  pictureSides,
  type HeaderFooterPicture,
  type HeaderSide,
} from '../core/header-pictures.js';
import type { ImagePart } from '../core/image.js';
import { markLoaded } from '../core/loaded-pictures.js';
import type { Worksheet } from '../core/worksheet.js';
import { officeRels, escapeAttribute, decodeText } from './xml.js';
import { invalid, optional } from './reader/budget.js';
import type { XmlNode } from './reader/node.js';
import type { Relationships } from './reader/package.js';

const vml = 'urn:schemas-microsoft-com:vml';
type Name = (typeof headerFields)[number];

// Excel names each shape by its place, such as LH or RFFIRST.
const places = headerFields.flatMap((name) =>
  headerSides.map((side) => {
    const kind = name.endsWith('Header') ? 'H' : 'F';
    const pages = name.startsWith('odd') ? '' : name.startsWith('even') ? 'EVEN' : 'FIRST';
    return { name, side, id: side[0]!.toUpperCase() + kind + pages };
  }),
);

export interface PlacedPicture extends HeaderFooterPicture {
  id: string;
}

// A sheet has at most one such part, and no other ID has this form.
export const headerRelationship = 'rIdHF';

/** The pictures of captured settings that the texts show. Excel also drops a picture when its
 * &G is removed. */
export function headerPictures(settings: HeaderFooter, sheet: Worksheet): PlacedPicture[] {
  const { pictures } = withoutForeignPictures(settings, sheet.workbook);
  return places.flatMap(({ name, side, id }) => {
    const picture = pictures?.[name]?.[side];
    if (!picture) return [];
    const imageId = sheet.workbook.checkImage(picture.imageId);
    return pictureSides(settings[name] ?? '').has(side) ? { ...picture, imageId, id } : [];
  });
}

// The picture frame of VML, which every picture shape refers to.
const frame = `<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/><v:formulas>${[
  'if lineDrawn pixelLineWidth 0',
  'sum @0 1 0',
  'sum 0 0 @1',
  'prod @2 1 2',
  'prod @3 21600 pixelWidth',
  'prod @3 21600 pixelHeight',
  'sum @0 0 1',
  'prod @6 1 2',
  'prod @7 21600 pixelWidth',
  'sum @8 21600 0',
  'prod @7 21600 pixelHeight',
  'sum @10 21600 0',
]
  .map((eqn) => `<v:f eqn="${eqn}"/>`)
  .join(
    '',
  )}</v:formulas><v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/><o:lock v:ext="edit" aspectratio="t"/></v:shapetype>`;

const points = (pixels: number) => Number((pixels * 0.75).toFixed(4));

/** The VML part of the pictures. Its shape ids start in the given block of 1024. */
export function headerDrawing(
  pictures: readonly PlacedPicture[],
  media: readonly ImagePart[],
  block: number,
): { drawing: string; relationships: string[] } {
  const refs = new Map<number, string>();
  const relationships: string[] = [];
  const shapes = pictures.map(({ id, imageId, width, height, altText }, index) => {
    const image = media[imageId];
    if (!image) throw new RangeError('Unknown workbook image');
    let ref = refs.get(imageId);
    if (!ref) {
      ref = 'rId' + (refs.size + 1);
      refs.set(imageId, ref);
      relationships.push(
        `<Relationship Id="${ref}" Type="${officeRels}/image" Target="../media/${image.name}.${image.extension}"/>`,
      );
    }
    const alt = altText ? ` alt="${escapeAttribute(altText)}"` : '';
    return `<v:shape id="${id}" o:spid="_x0000_s${block * 1024 + 1 + index}" type="#_x0000_t75" style="position:absolute;margin-left:0;margin-top:0;width:${points(width)}pt;height:${points(height)}pt;z-index:${index + 1}"${alt}><v:imagedata o:relid="${ref}" o:title="${escapeAttribute(image.name)}"/><o:lock v:ext="edit" rotation="t"/></v:shape>`;
  });
  return {
    // A sheet has at most 18 places, so one block of ids is enough.
    drawing: `<xml xmlns:v="${vml}" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${block}"/></o:shapelayout>${frame}${shapes.join('')}</xml>`,
    relationships,
  };
}

// Pixels for each unit of a VML length.
const units: Readonly<Record<string, number>> = {
  '': 1,
  px: 1,
  pt: 96 / 72,
  in: 96,
  cm: 96 / 2.54,
  mm: 96 / 25.4,
};
function length(style: string, property: string): number {
  for (const declaration of style.split(';')) {
    const [name, value] = declaration.split(':', 2).map((part) => part.trim().toLowerCase());
    if (name !== property) continue;
    const match = /^(\d+(?:\.\d+)?|\.\d+)\s*([a-z]*)$/.exec(value ?? '') ?? invalid();
    const unit = Object.hasOwn(units, match[2]!) ? units[match[2]!]! : invalid();
    return Number((Number(match[1]) * unit).toFixed(4));
  }
  return invalid();
}

/** Attach the pictures of a header drawing to the texts that show them. */
export function readHeaderPictures(
  sheet: Worksheet,
  drawing: XmlNode,
  rels: Relationships,
  images: ReadonlyMap<string, number>,
): void {
  const found = new Map<string, HeaderFooterPicture>();
  for (const shape of drawing.children) {
    if (shape.uri !== vml || shape.name !== 'shape') continue;
    optional(() => {
      const data = shape.children.find((n) => n.uri === vml && n.name === 'imagedata');
      const link = rels.get(data?.attrs['o:relid'] ?? '');
      const imageId = images.get(link?.kind === 'image' ? link.target : '') ?? invalid();
      const style = shape.attrs.style ?? '';
      const width = length(style, 'width'),
        height = length(style, 'height');
      const altText = decodeText(shape.attrs.alt ?? '');
      const id = shape.attrs.id ?? invalid();
      if (found.has(id)) return;
      const picture = { imageId, width, height, ...(altText && { altText }) };
      markLoaded(picture, sheet.workbook);
      found.set(id, picture);
    });
  }
  const pictures: Partial<Record<Name, Partial<Record<HeaderSide, HeaderFooterPicture>>>> = {};
  for (const { name, side, id } of places) {
    const picture = found.get(id);
    // Excel does not draw a picture without &G.
    if (!picture || !pictureSides(sheet.headerFooter[name] ?? '').has(side)) continue;
    // Skip values that a save would reject.
    optional(() => {
      captureHeaderFooter({ pictures: { [name]: { [side]: picture } } });
      (pictures[name] ??= {})[side] = picture;
    });
  }
  if (Object.keys(pictures).length) sheet.headerFooter.pictures = pictures;
}
