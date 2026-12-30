import { Workbook } from '@thegu/excelts';

export function orderReport() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Orders', { views: [{ state: 'frozen', ySplit: 4 }] });
  sheet.columns = [{ width: 18 }, { width: 24 }, { width: 12 }, { width: 15 }, { width: 16 }];
  const navy = 'FF173449';
  const teal = 'FF087468';
  const white = 'FFFFFFFF';
  const currency = '"$"#,##0.00';
  const fill = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const centered = { horizontal: 'center', vertical: 'middle' };

  sheet.mergeCells('A1:E1');
  const title = sheet.getCell('A1');
  title.value = 'December orders';
  title.style = {
    font: { bold: true, size: 19, color: { argb: white } },
    fill: fill(navy),
    alignment: centered,
  };
  sheet.getRow(1).height = 42;

  sheet.mergeCells('A2:E2');
  const subtitle = sheet.getCell('A2');
  subtitle.value = 'STUDIO SUPPLIES     /     DEC 2026     /     USD';
  subtitle.style = {
    font: { size: 10, bold: true, color: { argb: teal } },
    fill: fill('FFE0F2EE'),
    alignment: centered,
  };
  sheet.getRow(2).height = 25;
  sheet.getRow(3).height = 9;
  const header = sheet.addRow(['Order date', 'Item', 'Units', 'Unit price', 'Amount']);
  header.height = 25;
  header.eachCell((cell) => {
    cell.style = {
      font: { bold: true, color: { argb: white } },
      fill: fill(teal),
      alignment: centered,
    };
  });

  const orders = [
    ['2026-12-02', 'Sketchbooks', 12, 8.5],
    ['2026-12-04', 'Ink bottles', 8, 12.75],
    ['2026-12-08', 'Brush sets', 6, 24],
    ['2026-12-10', 'Paper pads', 10, 15.5],
    ['2026-12-14', 'Canvas boards', 15, 9.25],
  ];
  let total = 0;
  for (const [day, item, units, price] of orders) {
    const row = sheet.addRow([new Date(day), item, units, price]);
    const n = row.number;
    total += units * price;
    row.getCell(5).value = { formula: `C${n}*D${n}`, result: units * price };
    row.height = 24;
    row.eachCell((cell, c) => {
      cell.style = {
        font: { color: { argb: navy }, bold: c === 5 },
        fill: fill(n % 2 === 0 ? 'FFF0F5F7' : 'FFFAFCFD'),
        alignment: {
          horizontal: c === 2 ? 'left' : c > 3 ? 'right' : 'center',
          vertical: 'middle',
        },
      };
    });
    row.getCell(1).numFmt = 'dd mmm yyyy';
    row.getCell(4).numFmt = currency;
    row.getCell(5).numFmt = currency;
  }
  const end = sheet.rowCount;
  const summary = sheet.addRow([
    'Total',
    null,
    { formula: `SUM(C5:C${end})`, result: orders.reduce((sum, r) => sum + r[2], 0) },
    null,
    { formula: `SUM(E5:E${end})`, result: total },
  ]);
  summary.height = 28;
  summary.eachCell({ includeEmpty: true }, (cell, col) => {
    cell.style = {
      font: { bold: true, color: { argb: white } },
      fill: fill(navy),
      alignment: col === 5 ? { horizontal: 'right', vertical: 'middle' } : centered,
    };
  });
  summary.getCell(5).numFmt = currency;
  sheet.mergeCells('A12:E12');
  const link = sheet.getCell('A12');
  link.value = {
    text: 'ExcelTS  /  Sample report',
    hyperlink: 'https://github.com/TheGU/excelts',
    tooltip: 'Project repository',
  };
  link.font = { color: { argb: teal }, size: 10, underline: true };
  return book;
}
