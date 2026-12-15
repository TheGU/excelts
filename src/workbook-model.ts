import type { Workbook, WorkbookProperties } from './workbook.js';
import { DefinedNames, type DefinedNamesModel } from './core/defined-names.js';
import { Worksheet } from './core/worksheet.js';
import {
  applyWorksheetModel,
  checkTableNames,
  type WorksheetModel,
} from './core/worksheet-model.js';
import { imageSnapshot, type Image } from './core/image.js';
import { checkText } from './core/value.js';
import {
  validateWorkbookView,
  type WorkbookView,
  type CalculationProperties,
} from './xlsx/workbook-views.js';
import type { DocumentProperties } from './xlsx/metadata.js';

export interface ModelDetails {
  language?: string;
  revision?: string | number | Date;
  contentStatus?: string;
  themes?: Record<string, string>;
}

export interface WorkbookModel extends DocumentProperties, ModelDetails {
  properties: WorkbookProperties;
  worksheets: WorksheetModel[];
  sheets: WorksheetModel[];
  definedNames: DefinedNamesModel;
  views: WorkbookView[];
  calcProperties: CalculationProperties;
  media: (Image & { type: 'image' })[];
}

const labels = [
  'creator',
  'lastModifiedBy',
  'title',
  'subject',
  'keywords',
  'category',
  'description',
  'company',
  'manager',
] as const;
function metadata(source: DocumentProperties): DocumentProperties {
  const result: DocumentProperties = {};
  for (const key of labels) {
    const value = source[key];
    if (value !== undefined) checkText(value);
    result[key] = value;
  }
  for (const key of ['created', 'modified', 'lastPrinted'] as const) {
    const value = source[key];
    if (value !== undefined && (!(value instanceof Date) || !Number.isFinite(value.getTime())))
      throw new TypeError('Invalid workbook date');
    result[key] = value && new Date(value);
  }
  return result;
}

export function workbookModel(
  book: Workbook,
  images: readonly Image[],
  details: ModelDetails,
): WorkbookModel {
  const worksheets = book.worksheets.map((sheet) => sheet.model);
  return {
    ...metadata(book),
    ...structuredClone(details),
    properties: { ...book.properties },
    worksheets,
    sheets: worksheets.slice(),
    definedNames: book.definedNames.model,
    views: structuredClone(book.views),
    calcProperties: { ...book.calcProperties },
    media: images.map((image) => ({ ...imageSnapshot(image), type: 'image' })),
  };
}

export function restoreWorkbook(book: Workbook, input: WorkbookModel) {
  const model = structuredClone(input);
  const fields = metadata(model);
  const details: ModelDetails = {};
  for (const key of ['language', 'contentStatus'] as const) {
    const text = model[key];
    if (text !== undefined) {
      checkText(text);
      details[key] = text;
    }
  }
  if (model.revision !== undefined) {
    const revision = model.revision;
    if (typeof revision === 'string') checkText(revision);
    else if (!Number.isFinite(revision instanceof Date ? revision.getTime() : revision))
      throw new TypeError('Invalid revision');
    details.revision = revision;
  }
  if (model.themes !== undefined) {
    if (
      !model.themes ||
      typeof model.themes !== 'object' ||
      Object.values(model.themes).some((v) => typeof v !== 'string')
    )
      throw new TypeError('Invalid themes');
    details.themes = model.themes;
  }
  const date1904 = model.properties?.date1904 ?? false;
  const fullCalcOnLoad = model.calcProperties?.fullCalcOnLoad ?? true;
  if (typeof date1904 !== 'boolean' || typeof fullCalcOnLoad !== 'boolean')
    throw new TypeError('Invalid workbook properties');
  const views = model.views ?? [];
  for (const view of views) validateWorkbookView(view);
  const images = (model.media ?? []).map((image) => {
    if (image.type !== 'image' || image.filename !== undefined)
      throw new TypeError('Workbook models require embedded image data');
    return imageSnapshot(image);
  });
  const checkImage = (id: number) => {
    if (!Number.isInteger(id) || !images[id]) throw new RangeError('Unknown workbook image');
  };
  const sheets = new Map<number, Worksheet>();
  const names = new Set<string>();
  for (const item of model.worksheets ?? model.sheets) {
    const { id, name, properties } = item;
    if (!Number.isInteger(id) || id < 1 || id > 0xffffffff || sheets.has(id))
      throw new RangeError('Invalid worksheet ID');
    const sheet = new Worksheet(book, id, name, properties);
    const key = sheet.name.toLowerCase();
    if (names.has(key)) throw new RangeError('Duplicate worksheet name');
    names.add(key);
    applyWorksheetModel(sheet, item, checkImage);
    sheets.set(id, sheet);
  }
  checkTableNames(sheets.values());
  const definedNames = new DefinedNames(sheets);
  definedNames.model = model.definedNames ?? [];
  return {
    metadata: fields,
    views,
    images,
    sheets,
    definedNames,
    date1904,
    calcProperties: { fullCalcOnLoad },
    details,
  };
}
