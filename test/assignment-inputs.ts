import type { Cell, Worksheet, DataValidationOperator } from 'excelts';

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
