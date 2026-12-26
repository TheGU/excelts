import { checkedWorkbookProtection, type WorkbookProtection } from './core/protection.js';
import { loadedSheetNames } from './core/sheet-name.js';
import { looseFlag } from './core/loose.js';
import { dateTime } from './core/date.js';
import { mapOnce } from './core/model-copy.js';
import { modelTheme } from './xlsx/theme.js';
import type { WorkbookBase, WorkbookProperties } from './workbook.js';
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
  checkWorksheetId,
  cloneableModel,
  captureSheetSettings,
  restoreSheetSettings,
  worksheetModel,
  worksheetAssignment,
  type WorksheetModelAssignment,
  type WorksheetModel,
  type WorksheetModelInput,
} from './core/worksheet-model.js';
import { imageCapture, type Media, type WorkbookImage } from './core/image.js';
import { checkText } from './core/value.js';
import { checkedDefaultFont, type Font } from './core/style.js';
import {
  captureWorkbookView,
  type WorkbookView,
  type CalculationProperties,
} from './xlsx/workbook-views.js';
import { checkedCellStyles, checkedPalette, type NamedCellStyle } from './xlsx/cell-styles.js';
import { copyRevision, documentAuthors, type DocumentProperties } from './xlsx/metadata.js';

export interface ModelDetails {
  themes?: Record<string, string>;
  /** Absent until a load or an assignment. The workbook then uses Calibri 11. */
  defaultFont?: Font;
  /** The named cell styles of a loaded file, starting with Normal. */
  cellStyles?: NamedCellStyle[];
  /** The palette of a loaded file as ARGB values. */
  indexedColors?: string[];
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
  workbookProtection?: WorkbookProtection;
}

// ExcelJS declares live worksheets but normally supplies snapshots at runtime.
export type LiveWorksheet = Pick<WorksheetModel, 'id' | 'name' | 'state'> & {
  readonly model: WorksheetModelAssignment;
  getRow(index: number): unknown;
};

// Restoring a workbook only needs the worksheet bodies. Snapshots still
// expose complete sheets and settings for editing and package preparation.
export type WorkbookModelInput = Partial<
  Omit<
    WorkbookModel,
    'worksheets' | 'sheets' | 'properties' | 'calcProperties' | 'themes' | 'media'
  >
> & {
  worksheets: readonly (WorksheetModelInput | LiveWorksheet)[];
  themes?: Record<string, string> | readonly string[];
  media?: readonly (WorkbookImage | Media)[];
  sheets?: readonly (WorksheetModelInput | { id: number })[];
  properties?: Partial<WorkbookProperties>;
  calcProperties?: Partial<CalculationProperties>;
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
  const time = dateTime(input);
  if (time === undefined || !Number.isFinite(time)) throw new TypeError('Invalid workbook date');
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
    const value: unknown = source[key];
    // Keep other primitives as assigned. The writer decides what it can write.
    if (typeof value === 'string') checkText(value);
    else if (value != null && !Number.isFinite(value) && typeof value !== 'boolean')
      throw new TypeError('Invalid document property');
    result[key] = value as string | undefined;
  }
  for (const key of ['created', 'modified', 'lastPrinted'] as const) {
    const value = source[key];
    result[key] = value == null ? value : date(value);
  }
  return result;
}

function captureWorksheets(sheets: readonly Worksheet[], context: CaptureContext) {
  const settings = captureSheetSettings(sheets, context);
  return sheets.map((sheet, i) => worksheetModel(sheet, context, settings[i]));
}

function worksheetBodies(input: WorkbookModelInput['worksheets']): WorksheetModelInput[] {
  const items = Array.from(input);
  // Capture native sheets together so their shared styles and values stay linked.
  const local = items.filter((item): item is Worksheet => item instanceof Worksheet);
  const snapshots = local.length ? captureWorksheets(local, new ModelContext()) : [];
  if (local.length === items.length) return snapshots;
  let index = 0;
  return items.map((item) => {
    if (item instanceof Worksheet) return snapshots[index++]!;
    if (!('getRow' in item)) return cloneableModel(item);
    if (typeof item.getRow !== 'function') throw new TypeError('Expected a worksheet');
    const { id, name, state, model } = item;
    return worksheetAssignment(cloneableModel(model), { id, name, state });
  });
}

function detachedModel({ worksheets, sheets, ...rest }: WorkbookModelInput) {
  const bodies = worksheets ?? sheets;
  if (!Array.isArray(bodies) || (sheets != null && !Array.isArray(sheets)))
    throw new TypeError('Invalid workbook sheet list');
  // Only IDs participate in ordering. Never clone a live worksheet's owner graph.
  return structuredClone({
    ...rest,
    worksheets: worksheetBodies(bodies),
    sheets: sheets?.map(({ id }) => ({ id })),
  });
}

export function workbookModel(
  book: WorkbookBase,
  images: WorkbookImage[],
  details: ModelDetails,
): WorkbookModel {
  const context: CaptureContext = new ModelContext();
  const worksheets = captureWorksheets(book.registeredWorksheets, context);
  return {
    ...metadata(book, context.dates),
    ...documentAuthors(book),
    ...structuredClone(details),
    ...(book.workbookProtection && { workbookProtection: { ...book.workbookProtection } }),
    properties: { ...book.properties },
    worksheets,
    sheets: worksheets.slice(),
    definedNames: book.definedNames.model,
    ...book.definedNames.values,
    views: (book.views ?? []).map(mapOnce(captureWorkbookView)),
    calcProperties: { ...book.calcProperties },
    media: images,
  };
}

export function restoreWorkbook<Owner extends WorkbookBase>(
  book: Owner,
  input: WorkbookModelInput,
) {
  const model = detachedModel(input);
  const context: RestoreContext = new ModelContext();
  const fields = metadata(model, context.dates);
  const details: ModelDetails = {};
  if (model.themes !== undefined) {
    const themes = modelTheme(model.themes);
    if (themes) details.themes = themes;
  }
  if (model.defaultFont) details.defaultFont = checkedDefaultFont(model.defaultFont);
  const cellStyles = model.cellStyles && checkedCellStyles(model.cellStyles);
  if (cellStyles) details.cellStyles = cellStyles;
  if (model.indexedColors) details.indexedColors = checkedPalette(model.indexedColors);
  const date1904 = model.properties?.date1904 ?? false;
  // A missing setting takes the default. ExcelJS writes a null one as false.
  const calc = model.calcProperties?.fullCalcOnLoad;
  const fullCalcOnLoad = calc === undefined ? true : (looseFlag(calc) ?? false);
  if (typeof date1904 !== 'boolean' || typeof fullCalcOnLoad !== 'boolean')
    throw new TypeError('Invalid workbook properties');
  const views = (model.views ?? []).map(mapOnce(captureWorkbookView));
  const workbookProtection =
    model.workbookProtection == null
      ? undefined
      : checkedWorkbookProtection(model.workbookProtection);
  const images = Array.from(model.media ?? [], imageCapture('model'));
  const checkImage = (id: number) => {
    if (!Number.isInteger(id) || !images[id]) throw new RangeError('Unknown workbook image');
  };
  context.checkImage = checkImage;
  const sheets = new Map<number, Worksheet<Owner>>();
  const names = new Set<string>();
  // Workbook tab descriptors and worksheet bodies can arrive in different
  // orders. Match IDs once, preserving the first index for repeated entries.
  const { worksheets } = model;
  const positions = new Map<number, number>();
  for (const [index, tab] of (model.sheets ?? []).entries()) {
    if (!positions.has(tab.id)) positions.set(tab.id, index);
  }
  // Without descriptors ExcelJS traverses tabs in ID order. A shared zero
  // sort key keeps that order and lets the next appended sheet start at one.
  const unmatched = model.sheets == null ? 0 : -1;
  const loaded = loadedSheetNames(worksheets.map((item) => item.name));
  for (const [i, item] of worksheets.entries()) {
    const { id } = item;
    checkWorksheetId(id);
    if (sheets.has(id)) throw new RangeError('Invalid worksheet ID');
    const sheet = new Worksheet(book, id, loaded[i]!);
    sheet.orderNo = positions.get(id) ?? unmatched;
    const key = sheet.name.toLowerCase();
    if (names.has(key)) throw new RangeError(`Worksheet name already exists: ${sheet.name}`);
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
    workbookProtection,
  };
}
