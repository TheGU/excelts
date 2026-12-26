import type { ImagePart } from '../core/image.js';
import type { CellImage } from '../core/value.js';
import { declaration, escapeText } from './xml.js';

// A picture in a cell is a #VALUE! error that selects a rich value through the
// metadata part, as Excel 365 stores it. XlsxWriter writes the same parts.
const office = 'http://schemas.microsoft.com/office';
const richData = `${office}/spreadsheetml/2017/richdata`;
const contentType = 'application/vnd.ms-excel.';

// The flags for keys of rich values, the same in every file of Excel.
const flag = (name: string) => `<flag name="${name}" value="1"/>`;
const uncompared = [
  '_DisplayString',
  '_Flags',
  '_Format',
  '_SubLabel',
  '_Attribution',
  '_Icon',
  '_Display',
  '_CanonicalPropertyNames',
  '_ClassificationId',
];
const typesXml = `<rvTypesInfo xmlns="${office}/spreadsheetml/2017/richdata2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags><key name="_Self">${flag('ExcludeFromFile')}${flag('ExcludeFromCalcComparison')}</key>${uncompared.map((name) => `<key name="${name}">${flag('ExcludeFromCalcComparison')}</key>`).join('')}</keyFlags></global></rvTypesInfo>`;

/** The rich values of one export, shared by its sheets. */
export class CellImages {
  // Two maps, as a key of both would copy the text for every cell.
  readonly #numbers = new Map<number, Map<string | undefined, number>>();
  readonly #values: CellImage[] = [];

  /** The vm of a cell. The same picture with the same text is one rich value. */
  index(image: CellImage): number {
    let texts = this.#numbers.get(image.imageId);
    if (!texts) this.#numbers.set(image.imageId, (texts = new Map()));
    let number = texts.get(image.altText);
    if (number === undefined) texts.set(image.altText, (number = this.#values.push(image)));
    return number;
  }

  get size(): number {
    return this.#values.length;
  }

  /** The parts below xl/richData, with the names of their workbook relationships. */
  parts(media: readonly ImagePart[]) {
    const links = new Map<number, number>();
    // A record has a key for its text only if it has one.
    const structures: boolean[] = [];
    const values = this.#values.map(({ imageId, altText }) => {
      let link = links.get(imageId);
      if (link === undefined) links.set(imageId, (link = links.size));
      const text = altText !== undefined;
      if (!structures.includes(text)) structures.push(text);
      // 5 marks a picture that the file holds and that is not decorative.
      return `<rv s="${structures.indexOf(text)}"><v>${link}</v><v>5</v>${text ? `<v>${escapeText(altText)}</v>` : ''}</rv>`;
    });
    const relationships: string[] = [];
    const rels = Array.from(links.keys(), (imageId, i) => {
      const image = media[imageId];
      if (!image) throw new RangeError('Unknown workbook image');
      relationships.push(
        `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${image.name}.${image.extension}"/>`,
      );
      return `<rel r:id="rId${i + 1}"/>`;
    });
    const shapes = structures.map(
      (text) =>
        `<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/>${text ? '<k n="Text" t="s"/>' : ''}</s>`,
    );
    const part = (id: string, type: string, path: string, content: string, mime: string) => ({
      id,
      type,
      path: 'richData/' + path,
      content: declaration + content,
      contentType: contentType + mime + '+xml',
    });
    return {
      relationships,
      parts: [
        part(
          'richValueRel',
          `${office}/2022/10/relationships/richValueRel`,
          'richValueRel.xml',
          `<richValueRels xmlns="${office}/spreadsheetml/2022/richvaluerel" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${rels.join('')}</richValueRels>`,
          'richvaluerel',
        ),
        part(
          'richValue',
          `${office}/2017/06/relationships/rdRichValue`,
          'rdrichvalue.xml',
          `<rvData xmlns="${richData}" count="${values.length}">${values.join('')}</rvData>`,
          'rdrichvalue',
        ),
        part(
          'richValueStructure',
          `${office}/2017/06/relationships/rdRichValueStructure`,
          'rdrichvaluestructure.xml',
          `<rvStructures xmlns="${richData}" count="${shapes.length}">${shapes.join('')}</rvStructures>`,
          'rdrichvaluestructure',
        ),
        part(
          'richValueTypes',
          `${office}/2017/06/relationships/rdRichValueTypes`,
          'rdRichValueTypes.xml',
          typesXml,
          'rdrichvaluetypes',
        ),
      ],
    };
  }
}
