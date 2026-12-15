import { tableXml } from './table.js';
import { namesXml } from './names.js';
import { strToU8, zipSync } from 'fflate';
import type { Workbook } from '../workbook.js';
import { coreXml, appXml } from './metadata.js';
import { bookViewsXml, calcXml } from './workbook-views.js';
import { SharedStrings } from './shared-strings.js';
import { Styles } from './styles.js';
import { worksheetXml } from './worksheet.js';
import { declaration, escapeAttribute, officeRels, spreadsheet } from './xml.js';

const packageNamespace = 'http://schemas.openxmlformats.org/package/2006';
const contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

function relationships(entries: string[]): string {
  return `${declaration}<Relationships xmlns="${packageNamespace}/relationships">${entries.join('')}</Relationships>`;
}

function workbookParts(book: Workbook): Record<string, string> {
  const {
    worksheets: sheets,
    properties: { date1904 },
  } = book;
  const types = [
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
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
  let tableId = 0;

  for (const sheet of sheets) {
    const { id, name, state } = sheet;
    for (const _table of sheet.getTables()) {
      types.push(
        `<Override PartName="/xl/tables/table${++tableId}.xml" ContentType="${contentType}.table+xml"/>`,
      );
    }
    const path = `worksheets/sheet${id}.xml`;
    types.push(`<Override PartName="/xl/${path}" ContentType="${contentType}.worksheet+xml"/>`);
    links.push(`<Relationship Id="rId${id}" Type="${officeRels}/worksheet" Target="${path}"/>`);
    tabs.push(
      `<sheet name="${escapeAttribute(name)}" sheetId="${id}"${state === 'visible' ? '' : ` state="${state}"`} r:id="rId${id}"/>`,
    );
  }

  return {
    'docProps/core.xml': coreXml(book),
    'docProps/app.xml': appXml(book),
    '[Content_Types].xml': `${declaration}<Types xmlns="${packageNamespace}/content-types">${types.join('')}</Types>`,
    '_rels/.rels': relationships([
      `<Relationship Id="core" Type="${packageNamespace}/relationships/metadata/core-properties" Target="docProps/core.xml"/>`,
      `<Relationship Id="app" Type="${officeRels}/extended-properties" Target="docProps/app.xml"/>`,
      `<Relationship Id="rId1" Type="${officeRels}/officeDocument" Target="xl/workbook.xml"/>`,
    ]),
    'xl/workbook.xml': `${declaration}<workbook xmlns="${spreadsheet}" xmlns:r="${officeRels}">${date1904 ? '<workbookPr date1904="1"/>' : ''}${bookViewsXml(book.views)}<sheets>${tabs.join('')}</sheets>${namesXml(sheets, book.definedNames)}${calcXml(book.calcProperties)}</workbook>`,
    'xl/_rels/workbook.xml.rels': relationships(links),
  };
}

export function writeXlsx(book: Workbook): Uint8Array {
  const {
    worksheets: sheets,
    properties: { date1904 },
  } = book;
  if (!sheets.length) throw new Error('Add a worksheet before writing an XLSX file');
  const files: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(workbookParts(book))) {
    files[name] = strToU8(xml);
  }
  const strings = new SharedStrings();
  const styles = new Styles();
  let tableId = 0;
  for (const sheet of sheets) {
    const targets: string[] = [];
    const tableIds = sheet.getTables().map((table) => {
      const id = 'rId' + (targets.length + 1);
      const path = `tables/table${++tableId}.xml`;
      files['xl/' + path] = strToU8(tableXml(table.metadata, tableId));
      targets.push(`<Relationship Id="${id}" Type="${officeRels}/table" Target="../${path}"/>`);
      return id;
    });
    files[`xl/worksheets/sheet${sheet.id}.xml`] = strToU8(
      worksheetXml(sheet, {
        strings,
        styles,
        date1904,
        links: [],
        tableIds,
        relationships: targets,
      }),
    );
    if (targets.length)
      files[`xl/worksheets/_rels/sheet${sheet.id}.xml.rels`] = strToU8(relationships(targets));
  }
  files['xl/styles.xml'] = strToU8(styles.toXml());
  files['xl/sharedStrings.xml'] = strToU8(strings.toXml());
  // ZIP encodes local time. A fixed local date keeps identical exports reproducible.
  return zipSync(files, { mtime: new Date(2000, 0, 1) });
}
