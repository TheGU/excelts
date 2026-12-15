import { checkRow, MAX_COLUMNS } from './address.js';
export enum PaperSize {
  Legal = 5,
  Executive = 7,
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
  paperSize?: PaperSize;
  showRowColHeaders: boolean;
  showGridLines: boolean;
  firstPageNumber?: number;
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

export function pageSetup(input: Partial<PageSetup> = {}): PageSetup {
  const result: PageSetup = {
    orientation: 'portrait',
    horizontalDpi: 4294967295,
    verticalDpi: 4294967295,
    fitToPage:
      input.scale === undefined &&
      (input.fitToWidth !== undefined || input.fitToHeight !== undefined),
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
    ...input,
    margins: { ...margins, ...input.margins },
  };
  for (const key of Object.keys(choices) as (keyof typeof choices)[]) {
    if (!choices[key].includes(result[key])) throw new RangeError('Invalid page setup choice');
  }
  for (const key of ['horizontalDpi', 'verticalDpi', 'fitToWidth', 'fitToHeight'] as const)
    integer(result[key]);
  if (result.firstPageNumber !== undefined) integer(result.firstPageNumber);
  if (result.paperSize !== undefined) integer(result.paperSize, 1);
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

export function rowBreak(id: number, min = 0, max = MAX_COLUMNS - 1, man = 1): RowBreak {
  checkRow(id);
  integer(min, 0, MAX_COLUMNS - 1);
  integer(max, min, MAX_COLUMNS - 1);
  integer(man, 0, 1);
  return { id, min, max, man };
}
