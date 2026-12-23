import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Styles');

// Styles, Number Formats, Fonts and Alignment examples from the ExcelJS 4.4.0 README.
const importedStyles = new Excel.Workbook();
importedStyles.model = structuredClone(workbook.model);
const detachedStyleCell: Excel.CellModel = worksheet.getCell('A1').model;
detachedStyleCell.style.numFmt = '0.00%';
worksheet.getCell('A1').model = detachedStyleCell;
worksheet.getCell('A1').numFmt = '0.00%';
worksheet.getCell('A1').numFmt = '';
worksheet.getRow(2).numFmt = '';
worksheet.getColumn(3).style.numFmt = '';
const clearedFormat: string | undefined = worksheet.getCell('A1').numFmt;
void clearedFormat;
worksheet.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32, style: { font: { name: 'Arial Black' } } },
  { header: 'D.O.B.', key: 'DOB', width: 10, style: { numFmt: 'dd/mm/yyyy' } },
];
worksheet.getColumn(3).numFmt = '"£"#,##0.00;[Red]-"£"#,##0.00';
worksheet.getRow(2).font = {
  name: 'Comic Sans MS',
  family: 4,
  size: 16,
  underline: 'double',
  bold: true,
};

worksheet.getCell('A1').value = 1.6;
worksheet.getCell('A1').numFmt = '# ?/?';
worksheet.getCell('B1').value = 0.016;
worksheet.getCell('B1').numFmt = '0.00%';

worksheet.getCell('A1').font = {
  name: 'Comic Sans MS',
  family: 4,
  size: 16,
  underline: true,
  bold: true,
};
worksheet.getCell('A2').font = {
  name: 'Arial Black',
  color: { argb: 'FF00FF00' },
  family: 2,
  size: 14,
  italic: true,
};
worksheet.getCell('A3').font = { vertAlign: 'superscript' };
const font = { name: 'Arial', size: 12 };
worksheet.getCell('A3').font = font;
font.size = 20;
worksheet.getCell('A3').font!.bold = true;
worksheet.getCell('A3').style.font!.size = 18;
worksheet.getRow(2).font!.italic = true;
worksheet.getColumn(1).font!.name = 'Arial';

worksheet.getCell('A1').alignment = { vertical: 'top', horizontal: 'left' };
worksheet.getCell('B1').alignment = { vertical: 'middle', horizontal: 'center' };
worksheet.getCell('C1').alignment = { vertical: 'bottom', horizontal: 'right' };
worksheet.getCell('D1').alignment = { wrapText: true };
worksheet.getCell('E1').alignment = { indent: 1 };
worksheet.getCell('F1').alignment = { textRotation: 30 };
worksheet.getCell('G1').alignment = { textRotation: -45 };
worksheet.getCell('H1').alignment = { textRotation: 'vertical' };

// ExcelJS also permits direct mutation of the style object held by an axis.
const styledRow: Excel.Row & { style?: Partial<Excel.Style> } = worksheet.getRow(3);
if (styledRow.style) styledRow.style.font = { name: 'Arial', size: 11 };
worksheet.getColumn(4).style.numFmt = '0.000';
worksheet.getColumn(5).style.alignment = { horizontal: 'center', wrapText: true };

void workbook;

const sharedStyle: Partial<Excel.Style> = { font: { size: 12 }, numFmt: '0.0' };
worksheet.getCell('A11').style = sharedStyle;
worksheet.getCell('B11').style = sharedStyle;
sharedStyle.numFmt = '0.000';
sharedStyle.font!.size = 20;
worksheet.getCell('A11').style.alignment = { horizontal: 'right' };

worksheet.getCell('C11').style = { ...sharedStyle, numFmt: '0.00' };
worksheet.getColumn(1).style = sharedStyle;
styledRow.style = { ...sharedStyle };
const automaticColor: Partial<Excel.Color> = {};
const combinedColor: Partial<Excel.Color> = { argb: 'FF112233', theme: 3 };
worksheet.getCell('E8').font = { color: automaticColor };
worksheet.getCell('E8').fill = { type: 'pattern', pattern: 'solid', fgColor: combinedColor };
worksheet.getCell('E8').border = { left: { style: 'thin', color: combinedColor } };
const detailColor = { argb: 'FF112233' };
const detailEdge = { style: 'thin' as const, color: detailColor };
worksheet.getCell('D11').style = {
  font: { bold: true, color: detailColor },
  border: { left: detailEdge },
};
worksheet.getCell('E11').style = {
  font: { italic: true, color: detailColor },
  border: { right: detailEdge },
};
const linkedStops: Excel.GradientStop[] = [
  { position: 0, color: detailColor },
  { position: 1, color: { argb: 'FF445566' } },
];
const linkedPath: Excel.FillGradientPath = {
  type: 'gradient',
  gradient: 'path',
  center: { left: 0.25, top: 0.5 },
  stops: linkedStops,
};
worksheet.getCell('F11').fill = linkedPath;
worksheet.getCell('G11').fill = {
  type: 'gradient',
  gradient: 'angle',
  degree: 40,
  stops: linkedStops,
};
worksheet.getCell('H11').fill = { ...linkedPath, stops: linkedStops.slice() };
const modelRun: Excel.RichText = { text: 'Hello', font: { bold: true, color: detailColor } };
const modelLabel: Excel.CellRichTextValue = { richText: [modelRun, { text: '!' }] };
worksheet.getCell('I11').value = worksheet.getCell('J11').value = modelLabel;
worksheet.getCell('K11').value = { richText: modelLabel.richText };
worksheet.getCell('L11').value = { richText: [modelRun, { text: '?' }] };
worksheet.getCell('M11').font = modelRun.font!;
const sharedCopy = new Excel.Workbook();
sharedCopy.model = structuredClone(workbook.model);
const linkedSheet: Excel.Worksheet = sharedCopy.getWorksheet('Styles')!;
linkedSheet.getCell('D11').font!.color!.argb = 'FF445566';
linkedSheet.getCell('D11').border!.left!.style = 'medium';
const sharedEdgeColor: string | undefined = linkedSheet.getCell('E11').border?.right?.color?.argb;
void sharedEdgeColor;
const copiedLabel = linkedSheet.getCell('I11').value;
if (copiedLabel && typeof copiedLabel === 'object' && 'richText' in copiedLabel) {
  copiedLabel.richText[0]!.text = 'Bye';
  copiedLabel.richText.push({ text: '~' });
  copiedLabel.richText[0]!.font!.italic = true;
}
const copiedPath = linkedSheet.getCell('F11').fill;
if (copiedPath?.type === 'gradient' && copiedPath.gradient === 'path') {
  copiedPath.center.left = 0.75;
  copiedPath.stops[0]!.position = 0.1;
  copiedPath.stops.splice(1, 0, { position: 0.5, color: { argb: 'FF778899' } });
}
linkedSheet.getCell('A11').numFmt = '0.00';
linkedSheet.getCell('A11').font!.italic = true;
const sharedItalic: boolean | undefined = linkedSheet.getCell('C11').font?.italic;
void sharedItalic;
const columnItalic: boolean | undefined = linkedSheet.getColumn(1).style.font?.italic;
const rowItalic: boolean | undefined = linkedSheet.getRow(3).font?.italic;
void columnItalic;
void rowItalic;
const sharedNumberFormat: string | undefined = linkedSheet.getCell('B11').numFmt;
void sharedNumberFormat;

const titled = worksheet.addRow(['Section']);
titled.font = { bold: true };
const amounts = worksheet.getColumn(3);
amounts.numFmt = '0.00';
amounts.font = { italic: true };
const italic: boolean | undefined = titled.findCell(3)?.font?.italic;
void italic;
