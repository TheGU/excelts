import * as Excel from 'exceljs';

const workbook: Excel.Workbook = new Excel.Workbook();
const worksheet: Excel.Worksheet = workbook.addWorksheet('Decoration');

// Borders examples.
worksheet.getCell('A1').border = {
  top: { style: 'thin' },
  left: { style: 'thin' },
  bottom: { style: 'thin' },
  right: { style: 'thin' },
};
worksheet.getCell('A3').border = {
  top: { style: 'double', color: { argb: 'FF00FF00' } },
  left: { style: 'double', color: { argb: 'FF00FF00' } },
  bottom: { style: 'double', color: { argb: 'FF00FF00' } },
  right: { style: 'double', color: { argb: 'FF00FF00' } },
};
worksheet.getCell('A5').border = {
  diagonal: { up: true, down: true, style: 'thick', color: { argb: 'FFFF0000' } },
};

// Pattern and gradient fill examples, including the six digit coral color as published.
worksheet.getCell('A1').fill = {
  type: 'pattern',
  pattern: 'darkVertical',
  fgColor: { argb: 'FFFF0000' },
};
worksheet.getCell('A2').fill = {
  type: 'pattern',
  pattern: 'darkTrellis',
  fgColor: { argb: 'FFFFFF00' },
  bgColor: { argb: 'FF0000FF' },
};
worksheet.getCell('A3').fill = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'F08080' },
};
worksheet.getCell('A4').fill = {
  type: 'gradient',
  gradient: 'angle',
  degree: 0,
  stops: [
    { position: 0, color: { argb: 'FF0000FF' } },
    { position: 0.5, color: { argb: 'FFFFFFFF' } },
    { position: 1, color: { argb: 'FF0000FF' } },
  ],
};
worksheet.getCell('A5').fill = {
  type: 'gradient',
  gradient: 'path',
  center: { left: 0.5, top: 0.5 },
  stops: [
    { position: 0, color: { argb: 'FFFF0000' } },
    { position: 1, color: { argb: 'FF00FF00' } },
  ],
};

// Rich text example.
worksheet.getCell('A1').value = {
  richText: [
    {
      font: { size: 12, color: { theme: 0 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: 'This is ',
    },
    {
      font: { italic: true, size: 12, color: { theme: 0 }, name: 'Calibri', scheme: 'minor' },
      text: 'a',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' ',
    },
    {
      font: { size: 12, color: { argb: 'FFFF6600' }, name: 'Calibri', scheme: 'minor' },
      text: 'colorful',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' text ',
    },
    {
      font: { size: 12, color: { argb: 'FFCCFFCC' }, name: 'Calibri', scheme: 'minor' },
      text: 'with',
    },
    {
      font: { size: 12, color: { theme: 1 }, name: 'Calibri', family: 2, scheme: 'minor' },
      text: ' in-cell ',
    },
    {
      font: {
        bold: true,
        size: 12,
        color: { theme: 1 },
        name: 'Calibri',
        family: 2,
        scheme: 'minor',
      },
      text: 'format',
    },
  ],
};
const richTextCell: Excel.Cell = worksheet.getCell('A1');
const richText = richTextCell.value;
const richTextContent: string = richTextCell.text;
const richTextType: Excel.ValueType = richTextCell.type;
void [richText, richTextContent, richTextType];

const emptyLabel: Excel.CellRichTextValue = { richText: [] };
worksheet.getCell('H4').value = emptyLabel;
emptyLabel.richText.push({ text: 'Later' });
emptyLabel.richText.length = 0;

// Compact Rich Text Value example.
worksheet.getCell('B1').value = {
  richText: [{ text: 'This is ' }, { font: { italic: true }, text: 'italic' }],
};

// Cell protection example.
worksheet.getCell('A1').protection = { locked: false, hidden: true };
const protection = worksheet.getCell('A1').protection;
void protection;

// Style objects remain editable after the original assignment.
worksheet.getCell('A1').protection!.locked = true;
worksheet.getCell('A1').alignment!.horizontal = 'right';
worksheet.getCell('A1').style.border!.diagonal!.style = 'thin';
const gradient = worksheet.getCell('A4').fill;
if (gradient?.type === 'gradient') gradient.stops[0]!.color.argb = 'FF112233';

// Named style records remain writable after construction.
const alignment: Partial<Excel.Alignment> = {};
alignment.horizontal = 'center';
const color: Partial<Excel.Color> = {};
color.argb = 'FF112233';
const border: Excel.Border = { style: 'thin', color: { argb: 'FF112233' } };
border.style = 'double';
border.color!.argb = 'FF223344';
const diagonal: Excel.BorderDiagonal = {
  style: 'dotted',
  color: { argb: 'FF112233' },
  up: true,
  down: false,
};
diagonal.down = true;
const borders: Excel.Borders = {
  top: { style: 'thin' },
  left: { style: 'thin' },
  bottom: { style: 'thin' },
  right: { style: 'thin' },
  diagonal: { up: true, down: false },
};
borders.top!.style = 'double';
const editableProtection: Excel.Protection = { locked: true, hidden: false };
editableProtection.locked = false;
const pattern: Excel.FillPattern = {
  type: 'pattern',
  pattern: 'solid',
  fgColor: { argb: 'FF112233' },
};
pattern.fgColor!.argb = 'FF223344';
const angle: Excel.FillGradientAngle = {
  type: 'gradient',
  gradient: 'angle',
  degree: 0,
  stops: [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF556677' } },
  ],
};
angle.degree = 90;
angle.stops.splice(1, 0, { position: 0.5, color: { argb: 'FF223344' } });
const path: Excel.FillGradientPath = {
  type: 'gradient',
  gradient: 'path',
  center: { left: 0.5, top: 0.5 },
  stops: [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF556677' } },
  ],
};
path.center.left = 0.25;
path.stops[0]!.position = 0.25;
const stop: Excel.GradientStop = { position: 0.5, color: { argb: 'FF112233' } };
stop.color.argb = 'FF223344';
stop.position = 0.75;
const fill: Excel.Fill = angle;
if (fill.type === 'gradient' && fill.gradient === 'angle') {
  fill.degree = 180;
  fill.stops.splice(2, 0, { position: 0.75, color: { argb: 'FF334455' } });
}
const editableFillCell = worksheet.getCell('D1');
editableFillCell.fill = angle;
const editableFill = editableFillCell.fill;
if (editableFill?.type === 'gradient' && editableFill.gradient === 'angle') {
  editableFill.stops.splice(1, 0, { position: 0.25, color: { argb: 'FF445566' } });
}

const editedRun: Excel.RichText = {
  text: 'First',
  font: { bold: true, color: { argb: 'FF112233' } },
};
const editedLabel: Excel.CellRichTextValue = { richText: [editedRun] };
editedLabel.richText.push({ text: ' second' });
editedRun.text = 'Edited';
if (editedRun.font?.color) editedRun.font.color.argb = 'FF224466';
const editCell = worksheet.getCell('C1');
editCell.value = editedLabel;
const liveLabel = worksheet.getCell('C1').value;
if (liveLabel && typeof liveLabel === 'object' && 'richText' in liveLabel) {
  liveLabel.richText[0]!.text = 'Changed';
  liveLabel.richText.push({ text: '!' });
}
