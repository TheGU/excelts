// The same workflow runs against ExcelTS and an external ExcelJS installation.
export function report(Workbook) {
  const book = new Workbook();
  const sheet = book.addWorksheet('R&D "Q4"');
  sheet.columns = [
    { key: 'id', header: 'ID', width: 12 },
    { key: 'name', header: 'Name', width: 30 },
  ];
  sheet.addRow({ name: ' Ada & 李 <3 ', id: 1 });
  sheet.addRow([0, false, '', null, true, '=1+1']);
  sheet.getCell('AA8').value = 'line 1\r\nline 2';
  sheet.getCell('B6').value = -12.5;
  const second = book.addWorksheet('รายงาน');
  second.addRow(['Name', '😄']);
  return book;
}

export function snapshot(book) {
  return book.worksheets.map((sheet) => {
    const rows = [];
    sheet.eachRow((row, number) => {
      const cells = [];
      row.eachCell((cell) => cells.push([cell.address, cell.value]));
      rows.push([number, cells]);
    });
    return { name: sheet.name, id: sheet.id, rows };
  });
}

// Reuse the first ID without moving the replacement to the first tab.
export function editedReport(Workbook) {
  const book = new Workbook();
  book.addWorksheet('Removed');
  const sheet = book.addWorksheet('Edited');
  sheet.columns = [
    { key: 'name', header: 'Name', width: 11 },
    { key: 'A', header: 'Score', width: 16 },
  ];
  sheet.getCell('A1').value = 'Edited name';
  sheet.getColumn('name').width = 23;
  sheet.getColumn('A').width = 14;
  sheet.addRow(['old', 1, 2]).values = { name: 'Ada', A: 0 };
  sheet.getRows(4, 2)[1].values = [, false, , 5, null];
  book.removeWorksheet('Removed');
  book.addWorksheet().addRow(['Last']);
  return book;
}

export function datedReport(Workbook, date1904) {
  const book = new Workbook();
  book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Dates');
  sheet.addRow([new Date('2024-02-29T12:34:56.000Z'), 0.25, 42]);
  sheet.getCell('A1').numFmt = 'yyyy-mm-dd hh:mm:ss';
  sheet.getCell('B1').numFmt = '0.00%';
  sheet.getCell('C1').numFmt = '0.00 "kg"';
  return book;
}
