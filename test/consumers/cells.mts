import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Cells');
function lookup(rowOrAddress: number | string, column?: number | string): Excel.Cell {
  return worksheet.getCell(rowOrAddress, column);
}
function lookupAddress(address: number | string): Excel.Cell {
  return worksheet.getCell(address);
}
const cell: Excel.Cell = lookup('C3');
const sameCell: Excel.Cell = lookup(3, '3');
const sameAddress: Excel.Cell = lookupAddress('C3');
void [sameCell, sameAddress];
const anchor: Excel.Cell = worksheet.getCell('$C$3:A1');
const existing: Excel.Cell | undefined = worksheet.findCell(3, 3);
void [anchor, existing];

cell.value = new Date(1968, 5, 1);
const cellType: Excel.ValueType = cell.type;
const cellText: string = cell.text;
if (!('html' in cell) || typeof cell.html !== 'string') throw new Error('Missing Cell.html');
const cellHtml: string = cell.html;
const html = '<div>' + cellHtml + '</div>';
void [cellType, cellText, html];

worksheet.mergeCells('A4:B5');
const standalone = worksheet.getRow(5).model;
const modelEnd: number | undefined = standalone?.max;
const modelMaster: string | undefined = standalone?.cells?.[1]?.master;
const receiver = workbook.addWorksheet('Row copy');
receiver.getRow(5).model = standalone;
void [modelEnd, modelMaster];
const activeRow: Excel.Row | undefined = worksheet.findRow(5);
const activeRows: Excel.Row[] | undefined = worksheet.findRows(4, 2);
const activeLast: Excel.Row | undefined = worksheet.lastRow;
const activeFollower: Excel.Cell | undefined = worksheet.findCell(5, 2);
const rowFollower: Excel.Cell | undefined = activeRow?.findCell(2);
void [activeRows, activeLast, activeFollower, rowFollower];
const mergedCell: Excel.Cell = worksheet.getCell('B5');
mergedCell.value = 'Hello, World!';
const masterCell: Excel.Cell = worksheet.getCell('A4');
const mergedValue: Excel.CellValue = mergedCell.value;
const masterValue: Excel.CellValue = masterCell.value;
const mergedMaster: Excel.Cell = mergedCell.master;
const mergedStyle = mergedCell.style;
const masterStyle = masterCell.style;
mergedCell.style.font = { name: 'Arial', size: 12 };
const sharedFont: Partial<Excel.Font> | undefined = masterCell.style.font;
worksheet.unMergeCells('A4');
receiver.getRow(5).model = worksheet.getRow(5).model;
const releasedRow: Excel.Row | undefined = worksheet.findRow(5);
const releasedCell: Excel.Cell | undefined = worksheet.findCell(5, 2);
const clearedWidth: number | undefined = releasedRow?.cellCount;
const occupiedAfterUnmerge: number = worksheet.actualColumnCount;
void [releasedCell, clearedWidth, occupiedAfterUnmerge];
const unmergedStyle = mergedCell.style;
const unmergedFont: Partial<Excel.Font> = mergedCell.style.font;
void [
  mergedValue,
  masterValue,
  mergedMaster,
  mergedStyle,
  masterStyle,
  sharedFont,
  unmergedStyle,
  unmergedFont,
];

function rangeOverloadCoverage(
  sheet: Excel.Worksheet,
  range: Excel.Range,
  location: Excel.Location,
  mergeMethod: 'mergeCells' | 'mergeCellsWithoutStyle' | 'unMergeCells',
): void {
  range.decode();
  range.decode(range);
  range.decode('A1:B2');
  range.decode(location);
  range.decode(1, 1, 2, 2, 'Cells');
  range.decode('A1', 'B2', 'Cells');
  range.decode(['A1', 'B2']);
  range.decode(['A1', 'B2', 'Cells']);
  range.decode([1, 1, 2, 2]);
  range.decode([1, 1, 2, 2, 'Cells']);

  sheet[mergeMethod]();
  sheet[mergeMethod](range);
  sheet[mergeMethod]('A1:B2');
  sheet[mergeMethod](location);
  sheet[mergeMethod](1, 1, 2, 2, 'Cells');
  sheet[mergeMethod]('A1', 'B2', 'Cells');
  sheet[mergeMethod](['A1', 'B2']);
  sheet[mergeMethod](['A1', 'B2', 'Cells']);
  sheet[mergeMethod]([1, 1, 2, 2]);
  sheet[mergeMethod]([1, 1, 2, 2, 'Cells']);
}
void rangeOverloadCoverage;

const mergedByCells: Excel.Worksheet = workbook.addWorksheet('Merged by cells');
mergedByCells.getColumn(12).numFmt = '0.00';
mergedByCells.getRow(12).font = { bold: true };
mergedByCells.getCell('K10').font = { italic: true };
mergedByCells.mergeCells('K10', 'M12');
void workbook.xlsx.writeBuffer({ useStyles: true });
mergedByCells.unMergeCells('L11');
const restoredFormat: string | undefined = mergedByCells.findCell(12, 12)?.numFmt;
void restoredFormat;
const mergedByIndexes: Excel.Worksheet = workbook.addWorksheet('Merged by indexes');
mergedByIndexes.mergeCells(10, 11, 12, 13);

const cornerSheet = workbook.addWorksheet('Corners');
const corners: [string, string] = ['C5', 'A3'];
const coordinates: [number, number, number, number, string] = [5, 3, 3, 1, 'Corners'];
cornerSheet.mergeCells(corners);
cornerSheet.unMergeCells(coordinates);
cornerSheet.mergeCellsWithoutStyle([5, 3, 3, 1]);
cornerSheet.unMergeCells('C5:A3');
cornerSheet.mergeCells(['C3', 'A5', 'Corners']);
cornerSheet.unMergeCells(5, 3, 3, 1, 'Corners');
