import { promised } from '../promise.js';
import { imageMedia, imageStem, type ImagePart } from '../core/image.js';
import type { Workbook } from '../workbook.js';
import type { WorkbookModel } from '../workbook-model.js';
import { coreXml, appXml, type AppProperties, type DocumentProperties } from './metadata.js';
import { Styles } from './styles.js';
import { SharedStrings } from './shared-strings.js';
import { documentTheme, officeRelsXml, renderPackage, type PartGroup } from './write.js';
import { writeSettings, type XlsxWriteOptions } from './write-options.js';

/** An archive destination owns finalization. Only image payloads are binary. */
export interface XlsxPartSink {
  append(data: string | Uint8Array, options: { name: string }): unknown;
}
interface Part {
  name: string;
  content: string | Uint8Array;
}
type Groups = Map<PartGroup, Part[]>;

// Restore through the normal model boundary first. This excludes file sources,
// arbitrary ZIP entry names, and dangling sheet, table or drawing references.
function snapshot(
  book: Workbook,
  model: WorkbookModel,
  {
    useStyles,
    maxImplicitStyleCells,
    useSharedStrings,
    linkStyle,
  }: ReturnType<typeof writeSettings>,
): Groups {
  book.model = model;
  const media: ImagePart[] = [];
  for (let i = 0; ; i++) {
    const image = book.getImage(i);
    if (!image) break;
    media.push(imageMedia(image, i));
  }
  const groups: Groups = new Map();
  renderPackage(
    (group, name, content) => {
      const parts = groups.get(group) ?? [];
      parts.push({ name, content });
      groups.set(group, parts);
    },
    book,
    media,
    new Styles(useStyles, maxImplicitStyleCells, book, false, linkStyle),
    useSharedStrings ? new SharedStrings() : undefined,
    documentTheme(book),
  );
  return groups;
}

export function createPartWriters(createWorkbook: () => Workbook) {
  // A model is the identity of one explicit preparation. Compiling a new
  // snapshot never changes the owner or any other in-flight export.
  const prepared = new WeakMap<DocumentProperties, Groups>();
  function prepareModel(model: WorkbookModel, options: XlsxWriteOptions = {}): void {
    prepared.delete(model);
    const settings = writeSettings(options);
    const defaults = {
      creator: model.creator || 'ExcelJS',
      lastModifiedBy: model.lastModifiedBy || 'ExcelJS',
      created: model.created ?? new Date(),
      modified: model.modified ?? new Date(),
      useStyles: settings.useStyles,
      useSharedStrings: settings.useSharedStrings,
    };
    const groups = snapshot(createWorkbook(), { ...model, ...defaults }, settings);
    Object.assign(model, defaults);
    for (const [index, image] of (model.media ?? []).entries()) image.name = imageStem(index);
    prepared.set(model, groups);
  }
  function parts(model: WorkbookModel, group: PartGroup) {
    const groups = prepared.get(model) ?? snapshot(createWorkbook(), model, writeSettings());
    return groups.get(group) ?? [];
  }
  function write(group: PartGroup) {
    return promised(async (sink: XlsxPartSink, model: WorkbookModel) => {
      for (const { name, content } of parts(model, group)) {
        await sink.append(typeof content === 'string' ? content : content.slice(), { name });
      }
    });
  }
  // ExcelJS writes these two XML groups synchronously.
  function writeSync(group: 'tables' | 'drawings') {
    return (sink: XlsxPartSink, model: WorkbookModel): void => {
      for (const { name, content } of parts(model, group)) sink.append(content, { name });
    };
  }
  function properties<T extends DocumentProperties>(
    group: 'app' | 'core',
    serialize: (model: T) => string,
  ) {
    return promised(async (sink: XlsxPartSink, model: T) => {
      const part = prepared.get(model)?.get(group)?.[0];
      await sink.append(part?.content ?? serialize(model), { name: 'docProps/' + group + '.xml' });
    });
  }
  return {
    prepareModel,
    addOfficeRels: promised(async (sink: XlsxPartSink) => {
      await sink.append(officeRelsXml, { name: '_rels/.rels' });
    }),
    addApp: properties<AppProperties>('app', appXml),
    addCore: properties<DocumentProperties>('core', coreXml),
    addContentTypes: write('contentTypes'),
    addWorkbookRels: write('workbookRels'),
    addWorksheets: write('worksheets'),
    addSharedStrings: write('sharedStrings'),
    addDrawings: writeSync('drawings'),
    addTables: writeSync('tables'),
    addThemes: write('themes'),
    addStyles: write('styles'),
    addMedia: write('media'),
    addWorkbook: write('workbook'),
  };
}
export type PartWriters = ReturnType<typeof createPartWriters>;
