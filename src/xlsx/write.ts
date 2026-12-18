import { themeContentType } from './theme.js';
import type { writeSettings } from './write-options.js';
import type { Media } from '../core/image.js';
import { drawingXml } from './drawing.js';
import { noteParts, type NoteCell } from './notes.js';
import { tableXml } from './table.js';
import { namesXml } from './names.js';
import { strToU8, zipSync } from 'fflate';
import type { Workbook } from '../workbook.js';
import { coreXml, appXml } from './metadata.js';
import { bookViewsXml, calcXml } from './workbook-views.js';
import { SharedStrings } from './shared-strings.js';
import { Styles } from './styles.js';
import { worksheetXml, worksheetStart, worksheetEnd, type ExportContext } from './worksheet.js';
import { declaration, escapeAttribute, officeRels, spreadsheet } from './xml.js';

const packageNamespace = 'http://schemas.openxmlformats.org/package/2006';
const contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

function relationships(entries: string[]): string {
  return `${declaration}<Relationships xmlns="${packageNamespace}/relationships">${entries.join('')}</Relationships>`;
}

function workbookParts(
  book: Workbook,
  extras: ReadonlySet<string>,
  shared: boolean,
  hasTheme: boolean,
): Record<string, string> {
  const {
    worksheets: sheets,
    properties: { date1904 },
  } = book;
  const types = [
    ...extras,
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
    '<Default Extension="xml" ContentType="application/xml"/>',
    `<Override PartName="/xl/workbook.xml" ContentType="${contentType}.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="${contentType}.styles+xml"/>`,
  ];
  const links = [`<Relationship Id="styles" Type="${officeRels}/styles" Target="styles.xml"/>`];
  if (hasTheme) {
    types.push(`<Override PartName="/xl/theme/theme1.xml" ContentType="${themeContentType}"/>`);
    links.push(`<Relationship Id="theme" Type="${officeRels}/theme" Target="theme/theme1.xml"/>`);
  }
  if (shared) {
    types.push(
      `<Override PartName="/xl/sharedStrings.xml" ContentType="${contentType}.sharedStrings+xml"/>`,
    );
    links.push(
      `<Relationship Id="strings" Type="${officeRels}/sharedStrings" Target="sharedStrings.xml"/>`,
    );
  }
  const tabs: string[] = [];
  for (const sheet of sheets) {
    const { id, name, state } = sheet;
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

export interface StagedRows {
  context: ExportContext;
  notes: NoteCell[];
  dimension: string;
  end: string;
}

export function packageParts(
  book: Workbook,
  media: readonly Media[],
  styles: Styles,
  strings: SharedStrings | undefined,
  theme?: string,
  staged?: ReadonlyMap<number, StagedRows>,
) {
  const {
    worksheets: sheets,
    properties: { date1904 },
  } = book;
  if (!sheets.length) throw new Error('Add a worksheet before writing an XLSX file');
  const files: Record<string, Uint8Array> = {};
  const extras = new Set<string>();
  if (theme) files['xl/theme/theme1.xml'] = strToU8(theme);
  for (const image of media) {
    extras.add(`<Default Extension="${image.extension}" ContentType="image/${image.extension}"/>`);
    files[`xl/media/${image.name}.${image.extension}`] = image.buffer;
  }

  let tableId = 0;
  for (const sheet of sheets) {
    const rows = staged?.get(sheet.id);
    const targets: string[] = rows?.context.relationships ?? [];
    const tableIds = sheet.getTables().map((table) => {
      const id = 'rId' + (targets.length + 1);
      const path = `tables/table${++tableId}.xml`;
      extras.add(`<Override PartName="/xl/${path}" ContentType="${contentType}.table+xml"/>`);
      files['xl/' + path] = strToU8(tableXml(table.metadata, tableId));
      targets.push(`<Relationship Id="${id}" Type="${officeRels}/table" Target="../${path}"/>`);
      return id;
    });
    const images = sheet.getImages(),
      background = sheet.getBackgroundImageId();
    let drawingId: string | undefined, backgroundId: string | undefined;
    if (images.length) {
      const name = `drawing${sheet.id}.xml`;
      const refs: string[] = [];
      files['xl/drawings/' + name] = strToU8(drawingXml(images, media, refs));
      files[`xl/drawings/_rels/${name}.rels`] = strToU8(relationships(refs));
      extras.add(
        `<Override PartName="/xl/drawings/${name}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
      );
      drawingId = 'rId' + (targets.length + 1);
      targets.push(
        `<Relationship Id="${drawingId}" Type="${officeRels}/drawing" Target="../drawings/${name}"/>`,
      );
    }
    if (background !== undefined) {
      const image = media[background]!;
      backgroundId = 'rId' + (targets.length + 1);
      targets.push(
        `<Relationship Id="${backgroundId}" Type="${officeRels}/image" Target="../media/${image.name}.${image.extension}"/>`,
      );
    }
    const notes = noteParts(sheet, rows?.notes);
    let legacyId: string | undefined;
    if (notes) {
      extras.add(
        '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
      );
      const comments = `comments${sheet.id}.xml`,
        drawing = `drawings/vmlDrawing${sheet.id}.vml`;
      extras.add(
        `<Override PartName="/xl/${comments}" ContentType="${contentType}.comments+xml"/>`,
      );
      files['xl/' + comments] = strToU8(notes.comments);
      files['xl/' + drawing] = strToU8(notes.drawing);
      targets.push(
        `<Relationship Id="rId${targets.length + 1}" Type="${officeRels}/comments" Target="../${comments}"/>`,
      );
      legacyId = 'rId' + (targets.length + 1);
      targets.push(
        `<Relationship Id="${legacyId}" Type="${officeRels}/vmlDrawing" Target="../${drawing}"/>`,
      );
    }
    const context: ExportContext = {
      strings,
      styles,
      date1904,
      links: rows?.context.links ?? [],
      tableIds,
      legacyId,
      drawingId,
      backgroundId,
      relationships: targets,
    };
    files[`xl/worksheets/sheet${sheet.id}.xml`] = strToU8(
      rows ? worksheetStart(sheet, context, rows.dimension) : worksheetXml(sheet, context),
    );
    if (rows) rows.end = worksheetEnd(sheet, context);
    if (targets.length)
      files[`xl/worksheets/_rels/sheet${sheet.id}.xml.rels`] = strToU8(relationships(targets));
  }
  for (const [name, xml] of Object.entries(workbookParts(book, extras, !!strings, !!theme)))
    files[name] = strToU8(xml);
  files['xl/styles.xml'] = strToU8(styles.toXml());
  if (strings) files['xl/sharedStrings.xml'] = strToU8(strings.toXml());
  return files;
}

export function writeXlsx(
  book: Workbook,
  media: readonly Media[],
  { useStyles, useSharedStrings, level }: ReturnType<typeof writeSettings>,
  theme?: string,
): Uint8Array {
  const files = packageParts(
    book,
    media,
    new Styles(useStyles),
    useSharedStrings ? new SharedStrings() : undefined,
    theme,
  );
  // ZIP encodes local time. A fixed local date keeps identical exports reproducible.
  return zipSync(files, { level, mtime: new Date(2000, 0, 1) });
}
