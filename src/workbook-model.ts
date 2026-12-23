import { mapOnce } from './core/model-copy.js';
import { modelTheme } from './xlsx/theme.js';
import type { Workbook, WorkbookProperties } from './workbook.js';
import {
  DefinedNames,
  type DefinedNamesModel,
  type DefinedNameValues,
} from './core/defined-names.js';
import { Worksheet } from './core/worksheet.js';
import { ModelContext, type CaptureContext, type RestoreContext } from './core/cell-model.js';
import {
  applyWorksheetModel,
  checkTableNames,
  captureSheetSettings,
  restoreSheetSettings,
  worksheetModel,
  type WorksheetModel,
  type WorksheetModelInput,
} from './core/worksheet-model.js';
import { imageCapture, type WorkbookImage } from './core/image.js';
import { checkText } from './core/value.js';
import {
  captureWorkbookView,
  type WorkbookView,
  type CalculationProperties,
} from './xlsx/workbook-views.js';
import { copyRevision, documentAuthors, type DocumentProperties } from './xlsx/metadata.js';

export interface ModelDetails {
  themes?: Record<string, string>;
}

export interface WorkbookModel extends DocumentProperties, ModelDetails, DefinedNameValues {
  useStyles?: boolean;
  useSharedStrings?: boolean;
  properties: WorkbookProperties;
  worksheets: WorksheetModel[];
  sheets: WorksheetModel[];
  definedNames: DefinedNamesModel;
  views: WorkbookView[];
  calcProperties: CalculationProperties;
  media: WorkbookImage[];
}

export type WorkbookModelInput = Omit<WorkbookModel, 'worksheets' | 'sheets'> & {
  worksheets: WorksheetModelInput[];
  sheets: WorksheetModelInput[];
};

const labels = [
  'creator',
  'lastModifiedBy',
  'title',
  'subject',
  'keywords',
  'category',
  'language',
  'contentStatus',
  'description',
  'company',
  'manager',
] as const;
function documentDate(input: Date) {
  // structuredClone can return a Date with a different realm's prototype.
  // Check the native date slot without trusting public methods or coercion.
  let time: number;
  try {
    time = Date.prototype.getTime.call(input);
  } catch {
    throw new TypeError('Invalid workbook date');
  }
  if (!Number.isFinite(time)) throw new TypeError('Invalid workbook date');
  return new Date(time);
}

function metadata(source: DocumentProperties, dates: WeakMap<Date, Date>): DocumentProperties {
  const date = mapOnce(documentDate, dates);
  const revision = source.revision;
  const result: DocumentProperties = {
    revision:
      typeof revision === 'object' && revision !== null ? date(revision) : copyRevision(revision),
  };
  if (typeof result.revision === 'string') checkText(result.revision);
  for (const key of labels) {
    const value = source[key];
    if (value !== undefined) checkText(value);
    result[key] = value;
  }
  for (const key of ['created', 'modified', 'lastPrinted'] as const) {
    const value = source[key];
    result[key] = value === undefined ? undefined : date(value);
  }
  return result;
}

export function workbookModel(
  book: Workbook,
  images: WorkbookImage[],
  details: ModelDetails,
): WorkbookModel {
  const context: CaptureContext = new ModelContext();
  const sheets = book.worksheets;
  const settings = captureSheetSettings(sheets, context);
  const worksheets = sheets.map((sheet, i) => worksheetModel(sheet, context, settings[i]));
  return {
    ...metadata(book, context.dates),
    ...documentAuthors(book),
    ...structuredClone(details),
    properties: { ...book.properties },
    worksheets,
    sheets: worksheets.slice(),
    definedNames: book.definedNames.model,
    ...book.definedNames.values,
    views: book.views.map(mapOnce(captureWorkbookView)),
    calcProperties: { ...book.calcProperties },
    media: images,
  };
}

export function restoreWorkbook(book: Workbook, input: WorkbookModelInput) {
  const model = structuredClone(input);
  const context: RestoreContext = new ModelContext();
  const fields = metadata(model, context.dates);
  const details: ModelDetails = {};
  if (model.themes !== undefined) details.themes = modelTheme(model.themes);
  const date1904 = model.properties?.date1904 ?? false;
  const fullCalcOnLoad = model.calcProperties?.fullCalcOnLoad ?? true;
  if (typeof date1904 !== 'boolean' || typeof fullCalcOnLoad !== 'boolean')
    throw new TypeError('Invalid workbook properties');
  const views = (model.views ?? []).map(mapOnce(captureWorkbookView));
  const images = Array.from(model.media ?? [], imageCapture('model'));
  const checkImage = (id: number) => {
    if (!Number.isInteger(id) || !images[id]) throw new RangeError('Unknown workbook image');
  };
  const sheets = new Map<number, Worksheet>();
  const names = new Set<string>();
  // Workbook tab descriptors and worksheet bodies can arrive in different
  // orders. Match IDs once, preserving the first index for repeated entries.
  const worksheets = model.worksheets ?? model.sheets;
  const positions = new Map<number, number>();
  for (const [index, tab] of (model.sheets ?? worksheets).entries()) {
    if (!positions.has(tab.id)) positions.set(tab.id, index);
  }
  for (const item of worksheets) {
    const { id, name } = item;
    if (!Number.isInteger(id) || id < 1 || id > 0xffffffff || sheets.has(id))
      throw new RangeError('Invalid worksheet ID');
    const sheet = new Worksheet(book, id, name);
    sheet.orderNo = positions.get(id) ?? -1;
    const key = sheet.name.toLowerCase();
    if (names.has(key)) throw new RangeError('Duplicate worksheet name');
    names.add(key);
    sheets.set(id, sheet);
  }
  // Resolve local names against the complete staged workbook, including later tabs.
  const settings = restoreSheetSettings(worksheets, context);
  for (const [i, item] of worksheets.entries())
    applyWorksheetModel(sheets.get(item.id)!, item, checkImage, sheets, context, settings[i]);
  checkTableNames(sheets.values());
  const definedNames = new DefinedNames(sheets);
  definedNames.model = model.definedNames ?? [];
  definedNames.restoreValues(model);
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
