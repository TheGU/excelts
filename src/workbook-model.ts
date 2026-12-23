import { modelTheme } from './xlsx/theme.js';
import type { Workbook, WorkbookProperties } from './workbook.js';
import {
  DefinedNames,
  type DefinedNamesModel,
  type DefinedNameValues,
} from './core/defined-names.js';
import { Worksheet } from './core/worksheet.js';
import {
  ModelContext,
  captureRuleStyle,
  restoreRuleStyle,
  type CaptureContext,
  type RestoreContext,
} from './core/cell-model.js';
import {
  applyWorksheetModel,
  checkTableNames,
  conditionalModels,
  worksheetModel,
  type WorksheetModel,
} from './core/worksheet-model.js';
import { captureImage, type WorkbookImage } from './core/image.js';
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
function metadata(source: DocumentProperties): DocumentProperties {
  const result: DocumentProperties = { revision: copyRevision(source.revision) };
  if (typeof result.revision === 'string') checkText(result.revision);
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
  images: WorkbookImage[],
  details: ModelDetails,
): WorkbookModel {
  const tableNames = new Set<string>();
  const context: CaptureContext = new ModelContext();
  const sheets = book.worksheets;
  // Clone the lists together so a rule, style or threshold used on several
  // tabs has one editable counterpart in this workbook model.
  const formatting = conditionalModels(
    sheets.map((sheet) => sheet.conditionalFormattings),
    context,
    captureRuleStyle,
  );
  const worksheets = sheets.map((sheet, i) =>
    worksheetModel(sheet, tableNames, context, formatting[i]),
  );
  return {
    ...metadata(book),
    ...documentAuthors(book),
    ...structuredClone(details),
    properties: { ...book.properties },
    worksheets,
    sheets: worksheets.slice(),
    definedNames: book.definedNames.model,
    ...book.definedNames.values,
    views: book.views.map(captureWorkbookView),
    calcProperties: { ...book.calcProperties },
    media: images,
  };
}

export function restoreWorkbook(book: Workbook, input: WorkbookModel) {
  const model = structuredClone(input);
  const fields = metadata(model);
  const details: ModelDetails = {};
  if (model.themes !== undefined) details.themes = modelTheme(model.themes);
  const date1904 = model.properties?.date1904 ?? false;
  const fullCalcOnLoad = model.calcProperties?.fullCalcOnLoad ?? true;
  if (typeof date1904 !== 'boolean' || typeof fullCalcOnLoad !== 'boolean')
    throw new TypeError('Invalid workbook properties');
  const views = (model.views ?? []).map(captureWorkbookView);
  const images = Array.from(model.media ?? [], (image, id) => captureImage(image, id));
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
    const { id, name, properties } = item;
    if (!Number.isInteger(id) || id < 1 || id > 0xffffffff || sheets.has(id))
      throw new RangeError('Invalid worksheet ID');
    const sheet = new Worksheet(book, id, name, properties);
    sheet.orderNo = positions.get(id) ?? -1;
    const key = sheet.name.toLowerCase();
    if (names.has(key)) throw new RangeError('Duplicate worksheet name');
    names.add(key);
    sheets.set(id, sheet);
  }
  // Resolve local names against the complete staged workbook, including later tabs.
  const context: RestoreContext = new ModelContext();
  const formatting = conditionalModels(
    worksheets.map((sheet) => sheet.conditionalFormattings ?? []),
    context,
    restoreRuleStyle,
  );
  for (const [i, item] of worksheets.entries())
    applyWorksheetModel(sheets.get(item.id)!, item, checkImage, sheets, context, formatting[i]);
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
