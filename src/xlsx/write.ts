import { strToU8, zipSync } from 'fflate';
import type { Worksheet } from '../core/worksheet.js';
import { SharedStrings } from './shared-strings.js';
import { Styles } from './styles.js';
import { worksheetXml } from './worksheet.js';
import { declaration, escapeAttribute, officeRels, spreadsheet } from './xml.js';

const packageNamespace = 'http://schemas.openxmlformats.org/package/2006';
const contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

function relationships(entries: string[]): string {
  return `${declaration}<Relationships xmlns="${packageNamespace}/relationships">${entries.join('')}</Relationships>`;
}

function workbookParts(sheets: readonly Worksheet[], date1904: boolean): Record<string, string> {
  const types = [
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    `<Override PartName="/xl/workbook.xml" ContentType="${contentType}.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="${contentType}.styles+xml"/>`,
    `<Override PartName="/xl/sharedStrings.xml" ContentType="${contentType}.sharedStrings+xml"/>`,
  ];
  const links = [
    `<Relationship Id="styles" Type="${officeRels}/styles" Target="styles.xml"/>`,
    `<Relationship Id="strings" Type="${officeRels}/sharedStrings" Target="sharedStrings.xml"/>`,
  ];
  const tabs: string[] = [];

  for (const { id, name } of sheets) {
    const path = `worksheets/sheet${id}.xml`;
    types.push(`<Override PartName="/xl/${path}" ContentType="${contentType}.worksheet+xml"/>`);
    links.push(`<Relationship Id="rId${id}" Type="${officeRels}/worksheet" Target="${path}"/>`);
    tabs.push(`<sheet name="${escapeAttribute(name)}" sheetId="${id}" r:id="rId${id}"/>`);
  }

  return {
    '[Content_Types].xml': `${declaration}<Types xmlns="${packageNamespace}/content-types">${types.join('')}</Types>`,
    '_rels/.rels': relationships([
      `<Relationship Id="rId1" Type="${officeRels}/officeDocument" Target="xl/workbook.xml"/>`,
    ]),
    'xl/workbook.xml': `${declaration}<workbook xmlns="${spreadsheet}" xmlns:r="${officeRels}">${date1904 ? '<workbookPr date1904="1"/>' : ''}<bookViews><workbookView/></bookViews><sheets>${tabs.join('')}</sheets><calcPr fullCalcOnLoad="1"/></workbook>`,
    'xl/_rels/workbook.xml.rels': relationships(links),
  };
}

export function writeXlsx(sheets: readonly Worksheet[], date1904: boolean): Uint8Array {
  if (!sheets.length) throw new Error('Add a worksheet before writing an XLSX file');
  const files: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(workbookParts(sheets, date1904))) {
    files[name] = strToU8(xml);
  }
  const strings = new SharedStrings();
  const styles = new Styles();
  for (const sheet of sheets) {
    const targets: string[] = [];
    files[`xl/worksheets/sheet${sheet.id}.xml`] = strToU8(
      worksheetXml(sheet, { strings, styles, date1904, links: [], relationships: targets }),
    );
    if (targets.length)
      files[`xl/worksheets/_rels/sheet${sheet.id}.xml.rels`] = strToU8(relationships(targets));
  }
  files['xl/styles.xml'] = strToU8(styles.toXml());
  files['xl/sharedStrings.xml'] = strToU8(strings.toXml());
  // ZIP encodes local time. A fixed local date keeps identical exports reproducible.
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}
