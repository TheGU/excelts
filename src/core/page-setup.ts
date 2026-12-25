import { checkRow, MAX_COLUMNS } from './address.js';
export enum PaperSize {
  Legal = 5,
  Executive = 7,
  A3 = 8,
  A4 = 9,
  A5 = 11,
  B5 = 13,
  Envelope_10 = 20,
  Envelope_DL = 27,
  Envelope_C5 = 28,
  Envelope_B5 = 34,
  Envelope_Monarch = 37,
  Double_Japan_Postcard_Rotated = 82,
  K16_197x273_mm = 119,
}
// ExcelJS declares a separate const enum. Derive literal codes from our
// runtime enum so a caller can forward either declaration without a cast.
type PaperCode = `${PaperSize}` extends `${infer Code extends number}` ? Code : never;

export interface RowBreak {
  id: number;
  min: number;
  max: number;
  man: number;
}
export interface Margins {
  left: number;
  right: number;
  top: number;
  bottom: number;
  header: number;
  footer: number;
}
export interface PageSetup {
  margins: Margins;
  orientation: 'landscape' | 'portrait';
  horizontalDpi: number;
  verticalDpi: number;
  fitToPage: boolean;
  fitToWidth: number;
  fitToHeight: number;
  scale: number;
  pageOrder: 'downThenOver' | 'overThenDown';
  blackAndWhite: boolean;
  draft: boolean;
  cellComments: 'atEnd' | 'asDisplayed' | 'None';
  errors: 'dash' | 'blank' | 'NA' | 'displayed';
  paperSize?: PaperSize | PaperCode;
  showRowColHeaders: boolean;
  showGridLines: boolean;
  firstPageNumber?: number;
  // Set by a reload, as in ExcelJS. Export writes 1 beside a firstPageNumber unless this is false.
  useFirstPageNumber?: boolean;
  usePrinterDefaults?: boolean;
  copies?: number;
  horizontalCentered: boolean;
  verticalCentered: boolean;
  printArea?: string;
  printTitlesRow?: string;
  printTitlesColumn?: string;
}

const margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
const choices = {
  orientation: ['portrait', 'landscape'],
  pageOrder: ['downThenOver', 'overThenDown'],
  cellComments: ['atEnd', 'asDisplayed', 'None'],
  errors: ['dash', 'blank', 'NA', 'displayed'],
};
function integer(n: number, min = 0, max = 4294967295): void {
  if (!Number.isInteger(n) || n < min || n > max) throw new RangeError('Invalid page setup number');
}

const defaults = {
  orientation: 'portrait',
  horizontalDpi: 4294967295,
  verticalDpi: 4294967295,
  fitToPage: false,
  fitToWidth: 1,
  fitToHeight: 1,
  scale: 100,
  pageOrder: 'downThenOver',
  blackAndWhite: false,
  draft: false,
  cellComments: 'None',
  errors: 'displayed',
  showRowColHeaders: false,
  showGridLines: false,
  horizontalCentered: false,
  verticalCentered: false,
} satisfies Partial<PageSetup>;

const settings = [
  ...(Object.keys(defaults) as (keyof typeof defaults)[]),
  'paperSize',
  'firstPageNumber',
  'useFirstPageNumber',
  'usePrinterDefaults',
  'copies',
] as const;
const printNames = ['printArea', 'printTitlesColumn', 'printTitlesRow'] as const;

type PageFields = Omit<Partial<PageSetup>, 'margins'>;
export type PageSetupModelInput = PageFields & { margins?: Margins | null };

function copyField<K extends keyof PageFields>(result: PageFields, input: PageFields, key: K) {
  const value = input[key];
  if (value !== undefined) result[key] = value;
}

// Print names belong to the workbook. Capturing worksheet XML must not read them.
function copySettings(
  input: PageSetupModelInput,
  mode: 'initial' | 'export' | 'capture' | 'restore',
  initialFit?: boolean,
  copies?: WeakMap<Margins, Margins>,
) {
  const copy: Partial<PageSetup> = {};
  for (const key of settings) {
    if (key === 'fitToPage' && initialFit !== undefined) copy.fitToPage = initialFit;
    else copyField(copy, input, key);
  }
  if (mode !== 'export') for (const key of printNames) copyField(copy, input, key);
  // ExcelJS reloads worksheets without a pageMargins element with margins: null.
  const supplied = input.margins;
  const source = mode === 'restore' && supplied === null ? undefined : supplied;
  if (source !== undefined) {
    if (!source || typeof source !== 'object' || Array.isArray(source))
      throw new TypeError('Invalid page margins');
    let values = copies?.get(source);
    if (!values) {
      values = { ...margins };
      for (const key of Object.keys(margins) as (keyof Margins)[]) {
        const value = source[key];
        if (value !== undefined) values[key] = value;
      }
      copies?.set(source, values);
    }
    copy.margins = values;
  }
  return { copy, source };
}

function checked(copy: Partial<PageSetup>): PageSetup {
  const result: PageSetup = { ...defaults, ...copy, margins: copy.margins ?? { ...margins } };
  for (const key of Object.keys(choices) as (keyof typeof choices)[]) {
    if (!choices[key].includes(result[key])) throw new RangeError('Invalid page setup choice');
  }
  for (const key of ['horizontalDpi', 'verticalDpi', 'fitToWidth', 'fitToHeight'] as const)
    integer(result[key]);
  if (result.firstPageNumber !== undefined) integer(result.firstPageNumber);
  if (result.paperSize !== undefined) integer(result.paperSize, 1);
  if (result.copies !== undefined) integer(result.copies);
  for (const key of ['useFirstPageNumber', 'usePrinterDefaults'] as const) {
    if (result[key] !== undefined && typeof result[key] !== 'boolean')
      throw new TypeError('Invalid page setup flag');
  }
  integer(result.scale, 10, 400);
  for (const key of [
    'fitToPage',
    'draft',
    'blackAndWhite',
    'showRowColHeaders',
    'showGridLines',
    'horizontalCentered',
    'verticalCentered',
  ] as const) {
    if (typeof result[key] !== 'boolean') throw new TypeError('Invalid page setup flag');
  }
  for (const n of Object.values(result.margins))
    if (!Number.isFinite(n) || n < 0) throw new RangeError('Invalid page margin');
  return result;
}

// Creation derives fit mode from the supplied dimensions. A later assignment
// replaces the entire record and can omit fitToPage even with a width set.
export function initialPageSetup(input: Partial<PageSetup> = {}): PageSetup {
  const { copy, source } = copySettings(input, 'initial');
  const result = checked(copy);
  result.fitToPage =
    copy.fitToPage ?? (copy.scale === undefined && !!(copy.fitToWidth || copy.fitToHeight));
  if (source !== undefined) result.margins = source;
  return result;
}

export function pageSetup(input: Partial<PageSetup> = {}, initialFit?: boolean): PageSetup {
  return checked(copySettings(input, 'export', initialFit).copy);
}

export function pageSetupModel(
  input: PageSetupModelInput,
  mode: 'capture' | 'restore',
  copies: WeakMap<Margins, Margins>,
): Partial<PageSetup> {
  const { copy } = copySettings(input, mode, undefined, copies);
  // ExcelJS can retain the XML token in a loaded model despite its public union.
  const comments: string | undefined = copy.cellComments;
  if (comments === 'none') copy.cellComments = 'None';
  checked(copy);
  return copy;
}

// ExcelJS 4.4.0 uses this out-of-grid maximum for a break ending at XFD.
// Only importers translate it to the default. New edits use strict bounds.
export const excelJsDefaultBreakMax = 16838;

export function rowBreak(id: number, min = 0, max = MAX_COLUMNS - 1, man = 1): RowBreak {
  checkRow(id);
  integer(min, 0, MAX_COLUMNS - 1);
  integer(max, min, MAX_COLUMNS - 1);
  integer(man, 0, 1);
  return { id, min, max, man };
}
