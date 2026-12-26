import { checkText, type CellImage } from '../../core/value.js';
import { decodeText } from '../xml.js';
import { optional } from './budget.js';
import { child, children, type XmlNode } from './node.js';

const richData = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';

export interface RichParts {
  metadata: XmlNode;
  values: XmlNode;
  structures: XmlNode;
  /** richValueRel.xml. */
  links: XmlNode;
}

/** The pictures that the vm numbers of cells select. Only local images count.
 * Each list is walked once, as a file can point at one record many times. */
export function cellImages(
  { metadata, values, structures, links }: RichParts,
  imageId: (relationship: string) => number | undefined,
): ReadonlyMap<number, CellImage> {
  const result = new Map<number, CellImage>();
  const types = child(metadata, 'metadataTypes');
  const type = types
    ? children(types, 'metadataType').findIndex((item) => item.attrs.name === 'XLRICHVALUE') + 1
    : 0;
  const future = children(metadata, 'futureMetadata').find(
    (item) => item.attrs.name === 'XLRICHVALUE',
  );
  const records = child(metadata, 'valueMetadata');
  if (!type || !future || !records) return result;

  const shapes = children(structures, 's').map((shape) => {
    if (shape.attrs.t !== '_localImage') return undefined;
    const keys = children(shape, 'k').map((key) => key.attrs.n);
    return { link: keys.indexOf('_rvRel:LocalImageIdentifier'), text: keys.indexOf('Text') };
  });
  const rels = children(links, 'rel').map((rel) => rel.attrs['r:id']);
  const pictures = children(values, 'rv').map((record): CellImage | undefined => {
    const shape = shapes[Number(record.attrs.s)];
    if (!shape) return undefined;
    const fields = children(record, 'v');
    const relationship = rels[Number(fields[shape.link]?.text)];
    const id = relationship === undefined ? undefined : imageId(relationship);
    if (id === undefined) return undefined;
    const text = fields[shape.text]?.text;
    const altText =
      text === undefined
        ? undefined
        : optional(() => {
            const decoded = decodeText(text);
            checkText(decoded);
            return decoded;
          });
    return { imageId: id, ...(altText !== undefined && { altText }) };
  });
  const selected = children(future, 'bk').map((record) => {
    const value = child(record, 'extLst')
      ?.children.flatMap((ext) => ext.children)
      .find((item) => item.uri === richData && item.name === 'rvb');
    return pictures[Number(value?.attrs.i)];
  });
  children(records, 'bk').forEach((record, i) => {
    const link = children(record, 'rc').find((item) => Number(item.attrs.t) === type);
    const picture = link && selected[Number(link.attrs.v)];
    // Both cm and vm count from one.
    if (picture) result.set(i + 1, picture);
  });
  return result;
}
