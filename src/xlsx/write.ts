import { officeTheme } from './office-theme.js';
import { themeContentType } from './theme.js';
import type { writeSettings } from './write-options.js';
import { imageContentType, type ImagePart } from '../core/image.js';
import { chartDrawing } from './chart.js';
import { shapeWriter } from './shape.js';
import { isShape } from '../core/shape.js';
import { drawingXml } from './drawing.js';
import { excel2007 } from './excel-2007.js';
import { drawingContents, KeptWriter } from './kept-writer.js';
import { pivotParts } from './pivot-table.js';
import { relsPath } from './reader/paths.js';
import { headerDrawing, headerRelationship } from './header-pictures.js';
import { noteParts, type NoteCell } from './notes.js';
import { tableXml } from './table.js';
import { namesXml } from './names.js';
import { sheetMetadata } from './dynamic-arrays.js';
import { strToU8, zipSync } from 'fflate';
import type { WorkbookBase } from '../workbook.js';
import type { Worksheet } from '../core/worksheet.js';
import { coreXml, appXml, documentDefaults } from './metadata.js';
import { workbookProtectionXml } from './protection.js';
import { bookViewsXml, calcXml } from './workbook-views.js';
import { SharedStrings } from './shared-strings.js';
import { Styles } from './styles.js';
import { CellImages } from './cell-images.js';
import { worksheetXml, type captureSheetSettings, type ExportContext } from './worksheet.js';
import { declaration, escapeAttribute, officeRels, spreadsheet } from './xml.js';

const packageNamespace = 'http://schemas.openxmlformats.org/package/2006';
const contentType = 'application/vnd.openxmlformats-officedocument.spreadsheetml';

const vmlType =
  '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>';

export function commentReference(sheetId: number) {
  return Object.freeze({ commentName: 'comments' + sheetId, vmlDrawing: 'vmlDrawing' + sheetId });
}

function relationships(entries: string[]): string {
  return `${declaration}<Relationships xmlns="${packageNamespace}/relationships">${entries.join('')}</Relationships>`;
}

export const officeRelsXml = relationships([
  `<Relationship Id="rId1" Type="${officeRels}/officeDocument" Target="xl/workbook.xml"/>`,
  `<Relationship Id="rId2" Type="${packageNamespace}/relationships/metadata/core-properties" Target="docProps/core.xml"/>`,
  `<Relationship Id="rId3" Type="${officeRels}/extended-properties" Target="docProps/app.xml"/>`,
]);

export type PartGroup =
  | 'core'
  | 'app'
  | 'contentTypes'
  | 'officeRels'
  | 'workbook'
  | 'workbookRels'
  | 'themes'
  | 'media'
  | 'tables'
  | 'drawings'
  | 'worksheets'
  | 'styles'
  | 'sharedStrings';
type Emit = (group: PartGroup, name: string, content: string | Uint8Array) => void;

function workbookParts(
  emit: Emit,
  book: WorkbookBase,
  extras: ReadonlySet<string>,
  shared: boolean,
  hasTheme: boolean,
  date1904: boolean,
  dynamicArrays: boolean,
  pictures: CellImages,
  media: readonly ImagePart[],
  filters: ReadonlyMap<Worksheet, string>,
  kept: KeptWriter,
  staged?: ReadonlyMap<number, StagedRows>,
): void {
  const sheets = book.registeredWorksheets;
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
  const metadata = dynamicArrays || pictures.size > 0;
  if (metadata) {
    types.push(
      `<Override PartName="/xl/metadata.xml" ContentType="${contentType}.sheetMetadata+xml"/>`,
    );
    links.push(
      `<Relationship Id="metadata" Type="${officeRels}/sheetMetadata" Target="metadata.xml"/>`,
    );
  }
  if (pictures.size) {
    const rich = pictures.parts(media);
    for (const { id, type, path, content, contentType: mime } of rich.parts) {
      types.push(`<Override PartName="/xl/${path}" ContentType="${mime}"/>`);
      links.push(`<Relationship Id="${id}" Type="${type}" Target="${path}"/>`);
      emit('workbook', 'xl/' + path, content);
    }
    emit('workbook', 'xl/richData/_rels/richValueRel.xml.rels', relationships(rich.relationships));
  }
  if (shared) {
    types.push(
      `<Override PartName="/xl/sharedStrings.xml" ContentType="${contentType}.sharedStrings+xml"/>`,
    );
    links.push(
      `<Relationship Id="strings" Type="${officeRels}/sharedStrings" Target="sharedStrings.xml"/>`,
    );
  }
  const version = kept.excel2007 ? excel2007 : { properties: '', workbook: '' };
  const caches = kept.pivotCaches.map(([id, path], i) => {
    links.push(
      `<Relationship Id="pivotCache${i + 1}" Type="${officeRels}/pivotCacheDefinition" Target="${path}"/>`,
    );
    return `<pivotCache cacheId="${id}" r:id="pivotCache${i + 1}"/>`;
  });
  const tabs: string[] = [];
  // Streaming layout reserves slots for styles and the theme even if the
  // optional theme is absent. Shared strings take a slot only when emitted.
  let nextSheet = shared ? 4 : 3;
  for (const sheet of sheets) {
    const { id, name, state } = sheet;
    const path = `worksheets/sheet${id}.xml`;
    const rows = staged?.get(id);
    const relationship = 'rId' + (rows ? nextSheet++ : id);
    if (rows) rows.relationshipId = relationship;
    types.push(`<Override PartName="/xl/${path}" ContentType="${contentType}.worksheet+xml"/>`);
    links.push(
      `<Relationship Id="${relationship}" Type="${officeRels}/worksheet" Target="${path}"/>`,
    );
    tabs.push(
      `<sheet name="${escapeAttribute(name)}" sheetId="${id}"${state === 'visible' ? '' : ` state="${state}"`} r:id="${relationship}"/>`,
    );
  }

  emit('app', 'docProps/app.xml', appXml(book, sheets, version.properties));
  emit(
    'contentTypes',
    '[Content_Types].xml',
    `${declaration}<Types xmlns="${packageNamespace}/content-types">${types.join('')}</Types>`,
  );
  // A streamed archive starts with this part.
  if (!staged) emit('officeRels', '_rels/.rels', officeRelsXml);
  emit(
    'workbook',
    'xl/workbook.xml',
    `${declaration}<workbook xmlns="${spreadsheet}" xmlns:r="${officeRels}">${version.workbook}${date1904 ? '<workbookPr date1904="1"/>' : ''}${workbookProtectionXml(book.workbookProtection)}${bookViewsXml(book.views)}<sheets>${tabs.join('')}</sheets>${namesXml(sheets, book.definedNames, filters)}${calcXml(book.calcProperties)}${caches.length ? `<pivotCaches>${caches.join('')}</pivotCaches>` : ''}</workbook>`,
  );
  emit('workbookRels', 'xl/_rels/workbook.xml.rels', relationships(links));
  if (metadata) emit('workbook', 'xl/metadata.xml', sheetMetadata(dynamicArrays, pictures.size));
}

/** What a streamed sheet leaves for the parts written after it. */
export interface StagedRows {
  relationshipId?: string;
  background: ReturnType<typeof captureSheetSettings>['background'];
  context: ExportContext;
  notes: NoteCell[];
}

// Number the relationships of a sheet in the order its parts are generated. A
// streamed sheet refers to them before the parts exist.
export function sheetReferences(
  sheet: Worksheet,
  links: number,
  background: boolean,
  notes: boolean,
): Pick<ExportContext, 'tableIds' | 'drawingId' | 'backgroundId' | 'legacyId'> {
  let count = links;
  const next = () => 'rId' + ++count;
  const tableIds = sheet.getTables().map(next);
  const drawingId = drawingContents(sheet) ? next() : undefined;
  const backgroundId = background ? next() : undefined;
  // The comments part comes first, but only the drawing is named in the sheet.
  if (notes) count++;
  return { tableIds, drawingId, backgroundId, legacyId: notes ? next() : undefined };
}

// Streaming startup can prepare these two parts before there are any sheets.
// A later custom theme is encoded separately when its XML differs.
export function startPackage(theme: string) {
  const parts = new Map<PartGroup, { xml: string; bytes: Uint8Array }>();
  async function stage(group: PartGroup, xml: string): Promise<void> {
    parts.set(group, { xml, bytes: strToU8(xml) });
  }
  const ready = Promise.all([stage('themes', theme), stage('officeRels', officeRelsXml)]);
  return { parts, ready };
}

export function packageParts(
  book: WorkbookBase,
  media: readonly ImagePart[],
  styles: Styles,
  strings: SharedStrings | undefined,
  theme?: string,
  staged?: ReadonlyMap<number, StagedRows>,
  startup?: ReturnType<typeof startPackage>,
  pictures?: CellImages,
) {
  const files: Record<string, Uint8Array> = {};
  renderPackage(
    (group, name, content) => {
      const part = startup?.parts.get(group);
      files[name] =
        part?.xml === content
          ? part.bytes
          : typeof content === 'string'
            ? strToU8(content)
            : content;
    },
    book,
    media,
    styles,
    strings,
    theme,
    staged,
    pictures,
  );
  return files;
}

// Assign parts to their owning operation at the point of generation. The
// archive and append adapters share all relationship IDs and XML codecs.
export function renderPackage(
  emit: Emit,
  book: WorkbookBase,
  media: readonly ImagePart[],
  styles: Styles,
  strings: SharedStrings | undefined,
  theme?: string,
  staged?: ReadonlyMap<number, StagedRows>,
  // Streamed rows have taken their numbers already.
  pictures = new CellImages(),
) {
  const {
    registeredWorksheets: sheets,
    properties: { date1904 },
  } = book;
  if (!sheets.length) throw new Error('Add a worksheet before writing an XLSX file');
  const extras = new Set<string>();
  if (theme) emit('themes', 'xl/theme/theme1.xml', theme);
  for (const image of media) {
    // Extension defaults ignore case, so differently cased names share one entry.
    const extension = image.extension.toLowerCase();
    extras.add(`<Default Extension="${extension}" ContentType="${imageContentType(extension)}"/>`);
    emit('media', `xl/media/${image.name}.${image.extension}`, image.buffer);
  }

  const tableNames = new Set<string>();
  let tableId = 0;
  let noteBlock = 1;
  let dynamicArrays = false;
  const drawShape = shapeWriter();
  const kept = new KeptWriter(
    (path, content, links) => {
      emit('drawings', 'xl/' + path, content);
      if (links.length) emit('drawings', relsPath('xl/' + path), relationships(links));
    },
    extras,
    media,
    styles,
    (object, sheet, id) =>
      isShape(object)
        ? drawShape(object, sheet, id)
        : chartDrawing(object, sheet, id, { sheets, date1904, streamed: !!staged }),
  );
  const filters = new Map<Worksheet, string>();
  const pivots = pivotParts(book);
  for (const sheet of sheets) {
    const rows = staged?.get(sheet.id);
    // The asynchronous startup and media steps can yield after row commit.
    // The workbook calendar must still match the serials already staged.
    if (rows && rows.context.date1904 !== date1904)
      throw new Error('Set the date system before creating streaming worksheets');
    const targets: string[] = rows?.context.relationships ?? [];
    const drawing = drawingContents(sheet),
      background = rows ? rows.background : sheet.backgroundForExport();
    const notes = noteParts(sheet, rows?.notes, noteBlock);
    const references = sheetReferences(sheet, targets.length, background !== undefined, !!notes);
    sheet.getTables().forEach((table, i) => {
      const path = `tables/table${++tableId}.xml`;
      extras.add(`<Override PartName="/xl/${path}" ContentType="${contentType}.table+xml"/>`);
      emit(
        'tables',
        'xl/' + path,
        tableXml(table.captureMetadata(tableNames), tableId, styles, table.insertRow),
      );
      targets.push(
        `<Relationship Id="${references.tableIds[i]}" Type="${officeRels}/table" Target="../${path}"/>`,
      );
    });
    if (drawing) {
      const name = `drawing${sheet.id}.xml`;
      const refs: string[] = [];
      const anchors = kept.anchors(sheet, drawing, refs);
      emit('drawings', 'xl/drawings/' + name, drawingXml(drawing.images, media, refs, anchors));
      if (refs.length) emit('drawings', `xl/drawings/_rels/${name}.rels`, relationships(refs));
      extras.add(
        `<Override PartName="/xl/drawings/${name}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`,
      );
      targets.push(
        `<Relationship Id="${references.drawingId}" Type="${officeRels}/drawing" Target="../drawings/${name}"/>`,
      );
    }
    if (background !== undefined) {
      const image = media[background];
      if (!image) throw new RangeError('Unknown workbook image');
      targets.push(
        `<Relationship Id="${references.backgroundId}" Type="${officeRels}/image" Target="../media/${image.name}.${image.extension}"/>`,
      );
    }
    if (notes) {
      noteBlock += notes.blocks;
      extras.add(vmlType);
      const { commentName, vmlDrawing } = commentReference(sheet.id);
      const comments = commentName + '.xml',
        drawing = 'drawings/' + vmlDrawing + '.vml';
      extras.add(
        `<Override PartName="/xl/${comments}" ContentType="${contentType}.comments+xml"/>`,
      );
      emit('worksheets', 'xl/' + comments, notes.comments);
      emit('worksheets', 'xl/' + drawing, notes.drawing);
      targets.push(
        `<Relationship Id="rId${targets.length + 1}" Type="${officeRels}/comments" Target="../${comments}"/>`,
      );
      targets.push(
        `<Relationship Id="${references.legacyId}" Type="${officeRels}/vmlDrawing" Target="../${drawing}"/>`,
      );
    }
    const uses = rows?.context.uses ?? {};
    if (!rows)
      emit(
        'worksheets',
        `xl/worksheets/sheet${sheet.id}.xml`,
        worksheetXml(sheet, {
          strings,
          styles,
          date1904,
          pictures,
          links: [],
          relationships: targets,
          uses,
          ...references,
        }),
      );
    if (uses.headerPictures) {
      const name = `vmlDrawingHF${sheet.id}.vml`;
      const part = headerDrawing(uses.headerPictures, media, noteBlock++);
      extras.add(vmlType);
      emit('drawings', 'xl/drawings/' + name, part.drawing);
      emit('drawings', `xl/drawings/_rels/${name}.rels`, relationships(part.relationships));
      targets.push(
        `<Relationship Id="${headerRelationship}" Type="${officeRels}/vmlDrawing" Target="../drawings/${name}"/>`,
      );
    }
    dynamicArrays ||= !!uses.dynamicArrays;
    if (uses.filterRange !== undefined) filters.set(sheet, uses.filterRange);
    for (const table of [...(sheet.preserved?.pivotTables ?? []), ...(pivots.get(sheet) ?? [])])
      targets.push(
        `<Relationship Id="rId${targets.length + 1}" Type="${officeRels}/pivotTable" Target="../${kept.part(table)}"/>`,
      );
    if (targets.length)
      emit('worksheets', `xl/worksheets/_rels/sheet${sheet.id}.xml.rels`, relationships(targets));
  }
  emit('core', 'docProps/core.xml', coreXml(book, staged ? book : documentDefaults(book)));
  workbookParts(
    emit,
    book,
    extras,
    !!strings,
    !!theme,
    date1904,
    dynamicArrays,
    pictures,
    media,
    filters,
    kept,
    staged,
  );
  emit('styles', 'xl/styles.xml', styles.toXml());
  if (strings) emit('sharedStrings', 'xl/sharedStrings.xml', strings.toXml());
}

// ExcelJS carries imported themes forward and always writes a theme relationship.
// Supply the default at export time so an edit there keeps the package complete.
export function documentTheme(book: WorkbookBase) {
  return book.themeForExport ?? officeTheme;
}

export function writeXlsx(
  book: WorkbookBase,
  media: readonly ImagePart[],
  settings: ReturnType<typeof writeSettings>,
): Uint8Array {
  const { useStyles, maxImplicitStyleCells, useSharedStrings, linkStyle, level } = settings;
  const files = packageParts(
    book,
    media,
    new Styles(useStyles, maxImplicitStyleCells, book, false, linkStyle),
    useSharedStrings ? new SharedStrings() : undefined,
    documentTheme(book),
  );
  // ZIP encodes local time. A fixed local date keeps identical exports reproducible.
  return zipSync(files, { level, mtime: new Date(2000, 0, 1) });
}
