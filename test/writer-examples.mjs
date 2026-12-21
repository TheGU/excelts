// ExcelJS 4.4.0 Streaming XLSX Writer. Use independent sheets for the two grids.
export function writeRows(book) {
  const rows = book.addWorksheet('Rows');
  rows.columns = [{ key: 'id' }, { key: 'name' }, { key: 'etc' }];
  for (let i = 1; i <= 3; i++) {
    const row = rows.addRow({ id: i, name: 'Repeated', etc: 'Detail ' + i });
    row.getCell(2).font = { bold: true };
    row.commit();
  }
  rows.commit();
  const merged = book.addWorksheet('Merged');
  merged.mergeCells('A1:B2');
  merged.getCell('A1').value = 'I am merged';
  merged.getCell('C1').value = 'I am not';
  merged.getCell('C2').value = 'Neither am I';
  merged.getRow(2).commit();
  // Let workbook commit finish this sheet and an uncommitted row on another.
  book.addWorksheet('Pending').addRow(['Last']);
}
