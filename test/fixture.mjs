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
