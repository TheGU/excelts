// The README's JavaScript string has a single escape before the minus sign.
// JavaScript evaluates that escape as just the minus sign.
export const currency = '"£"#,##0.00;[Red]-"£"#,##0.00';
export const alignments = [
  { vertical: 'top', horizontal: 'left' },
  { vertical: 'middle', horizontal: 'center' },
  { vertical: 'bottom', horizontal: 'right' },
  { wrapText: true },
  { indent: 1 },
  { textRotation: 30 },
  { textRotation: -45 },
  { textRotation: 'vertical' },
];

export function addStyleExamples(book) {
  const sheet = book.addWorksheet('Defaults');
  sheet.getCell('A1').numFmt = '0.00%';
  sheet.columns = [
    { header: 'Id', key: 'id', width: 10 },
    { header: 'Name', key: 'name', width: 32, style: { font: { name: 'Arial Black' } } },
    { header: 'D.O.B.', key: 'DOB', width: 10, style: { numFmt: 'dd/mm/yyyy' } },
  ];
  sheet.getColumn(3).numFmt = currency;
  sheet.getRow(2).font = {
    name: 'Comic Sans MS',
    family: 4,
    size: 16,
    underline: 'double',
    bold: true,
  };
  sheet.getRow(2).values = [1, 'Ada', 12.5];
  sheet.addRow([2, 'Li', -2.75]);
  const numbers = book.addWorksheet('Numbers');
  numbers.getCell('A1').value = 1.6;
  numbers.getCell('A1').numFmt = '# ?/?';
  numbers.getCell('B1').value = 0.016;
  numbers.getCell('B1').numFmt = '0.00%';
  const fonts = book.addWorksheet('Fonts');
  fonts.getCell('A1').font = {
    name: 'Comic Sans MS',
    family: 4,
    size: 16,
    underline: true,
    bold: true,
  };
  fonts.getCell('A2').font = {
    name: 'Arial Black',
    color: { argb: 'FF00FF00' },
    family: 2,
    size: 14,
    italic: true,
  };
  fonts.getCell('A3').font = { vertAlign: 'superscript' };
  fonts.getCell('A4').font = fonts.getCell('A3').font;
  const font = { name: 'Arial', size: 12 };
  fonts.getCell('A3').font = font;
  font.size = 20;
  const aligned = book.addWorksheet('Alignment');
  alignments.forEach((value, i) => {
    aligned.getCell(1, i + 1).alignment = { ...value };
  });
  const edited = book.addWorksheet('Edits');
  edited.getColumn(2).style.numFmt = '0.000';
  edited.getColumn(2).style.font = { name: 'Column' };
  edited.getRow(2).style.font = { name: 'Row' };
  edited.getRow(2).style.alignment = { horizontal: 'right' };
  edited.getCell('B2').value = 7;
  edited.getCell('B3').value = 8;
}
