import { Workbook } from '@thegu/excelts';

// Give each documented worksheet section a distinct value we can observe after import.
export async function selectionBytes() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Selection', {
    properties: { tabColor: { argb: 'FF91ABCD' }, defaultRowHeight: 23 },
    views: [{ state: 'frozen', ySplit: 1 }],
    pageSetup: {
      orientation: 'landscape',
      horizontalCentered: true,
      margins: { left: 0.42, right: 0.5, top: 0.5, bottom: 0.5, header: 0.3, footer: 0.3 },
    },
    headerFooter: { oddHeader: '&CSelection' },
  });
  sheet.getColumn(1).width = 24;
  sheet.getCell('A1').value = 'keep';
  sheet.getCell('A2').value = { text: 'site', hyperlink: 'https://example.org/' };
  sheet.getCell('B2').dataValidation = { type: 'list', formulae: ['"yes,no"'] };
  sheet.mergeCells('C1:D1');
  sheet.getCell('C1').value = 'merged';
  sheet.autoFilter = 'A1:B2';
  sheet.getRow(3).addPageBreak(1, 4);
  sheet.addTable({ name: 'Items', ref: 'A5', columns: [{ name: 'Code' }], rows: [['one']] });
  sheet.addConditionalFormatting({ ref: 'B2:B6', rules: [{ type: 'dataBar', gradient: false }] });
  const image = book.addImage({
    extension: 'gif',
    base64: 'R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==',
  });
  sheet.addBackgroundImage(image);
  sheet.addImage(image, 'D2:E3');
  await sheet.protect('');
  return book.xlsx.writeBuffer();
}
