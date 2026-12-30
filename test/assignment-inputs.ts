import type { Cell, Worksheet, DataValidationOperator } from '@thegu/excelts';

// ExcelJS 4.4.0 declares a const enum without the A3 extension.
const enum OriginalPaper {
  Legal = 5,
  A4 = 9,
}
declare const sheet: Worksheet;
declare const paper: OriginalPaper;
sheet.pageSetup = { paperSize: paper };
// @ts-expect-error Unsupported paper size literals remain invalid.
sheet.pageSetup = { paperSize: 3 };
declare const cell: Cell;
declare const validation: {
  type: 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom';
  operator?: DataValidationOperator;
  formulae: readonly (string | number | Date)[];
};
cell.dataValidation = validation;
// @ts-expect-error A boolean is not a bound.
cell.dataValidation = { type: 'date', formulae: [true] };
declare const inset: Number[];
cell.note = { texts: [{ text: 'Boxed' }], margins: { inset } };
const margin: number | undefined =
  typeof cell.note === 'object' ? cell.note.margins?.inset?.[0] : undefined;
void margin;
// @ts-expect-error Strings cannot represent a numeric margin.
cell.note = { margins: { inset: ['1'] } };

// ExcelJS declares the worksheet settings and workbook media records. A live
// worksheet snapshot also contains row data and registered image placements.
declare const legacySheet: Pick<
  import('@thegu/excelts').WorksheetModel,
  | 'id'
  | 'name'
  | 'properties'
  | 'pageSetup'
  | 'headerFooter'
  | 'rowBreaks'
  | 'views'
  | 'autoFilter'
  | 'merges'
> & { media: import('@thegu/excelts').Media[] };
sheet.model = legacySheet;
sheet.model = { ...legacySheet, rows: sheet.model.rows };
const restoredRows: import('@thegu/excelts').RowModel[] = sheet.model.rows;
const registeredId: number = sheet.model.media[0]!.imageId;
void [restoredRows, registeredId];
// @ts-expect-error A partial worksheet assignment is not a complete snapshot.
const snapshot: import('@thegu/excelts').WorksheetModel = legacySheet;
void snapshot;
declare const destination: import('@thegu/excelts').Workbook;
// @ts-expect-error The workbook boundary needs complete models for its tabs.
destination.model = { worksheets: [{ ...legacySheet, state: 'visible' }] };
// @ts-expect-error Partial inputs cannot use arbitrary image records.
sheet.model = { ...legacySheet, media: [{ type: 'image', filename: 'local.png' }] };
// @ts-expect-error Rows still need addresses and cell records.
sheet.model = { ...legacySheet, rows: [42] };

// The dimensions may come from an independently loaded workbook library.
declare const scaleSheet: {
  id: number;
  name: string;
  columns: Array<Partial<{ width: number; isCustomWidth: boolean }>>;
  getColumn(key: string | number): { width?: number; isCustomWidth: boolean };
  getRow(row: number): { height: number };
  findRow(row: number): { height: number } | undefined;
};
declare const point: import('@thegu/excelts').Anchor;
point.worksheet = scaleSheet;
const currentScale: import('@thegu/excelts').AnchorWorksheet | undefined = point.worksheet;
void currentScale;
// @ts-expect-error Scaling requires a sparse row lookup.
point.worksheet = { ...scaleSheet, findRow: false };
// @ts-expect-error Other library implementations need not expose the full ExcelTS API.
const concreteSheet: Worksheet | undefined = point.worksheet;
void concreteSheet;

// ExcelJS declares live worksheet objects and theme lists in its workbook model.
declare const sheetFromLegacy: {
  id: number;
  name: string;
  state: import('@thegu/excelts').WorksheetState;
  getRow(index: number): { height: number };
  model: typeof legacySheet;
};
declare const legacyBook: {
  worksheets: (typeof sheetFromLegacy)[];
  sheets: (typeof legacySheet)[];
  themes: string[];
  media: import('@thegu/excelts').Media[];
};
declare const writer: import('@thegu/excelts').stream.xlsx.WorkbookWriter;
destination.model = legacyBook;
writer.model = legacyBook;
writer.model = { worksheets: [sheet], themes: [] };
const firstBody: import('@thegu/excelts').WorksheetModel = destination.model.worksheets[0]!;
const themePart: string | undefined = writer.model.themes?.theme1;
void [firstBody, themePart];
// @ts-expect-error A list of filenames cannot supply workbook image bytes.
writer.model = { ...legacyBook, media: ['image1.png'] };
// @ts-expect-error Theme entries are XML strings.
destination.model = { ...legacyBook, themes: [{}] };
declare const workbookReader: import('@thegu/excelts').stream.xlsx.WorkbookReader;
workbookReader.model = legacyBook;
workbookReader.model = destination.model;
workbookReader.model = undefined;

const independentTabs = destination.worksheets;
writer.worksheets = independentTabs;
workbookReader.worksheets = independentTabs;
const foreignValue: unknown = writer.worksheets[0]?.getRow(1).getCell(1).value;
void foreignValue;
writer.worksheets = undefined;
workbookReader.worksheets = undefined;
// @ts-expect-error A document rejects assignment in both runtimes.
destination.worksheets = independentTabs;
// @ts-expect-error Only arrays can be used for the compatibility list.
writer.worksheets = sheet;
