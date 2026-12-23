import * as Excel from 'exceljs';

const memory = new Excel.stream.xlsx.WorkbookWriter({ filename: '' });
memory.addWorksheet('Original').addRow([17]).commit();
await memory.commit();

const workbook: Excel.stream.xlsx.WorkbookWriter = new Excel.stream.xlsx.WorkbookWriter({
  filename: './streamed-workbook.xlsx',
  zip: {
    forceZip64: true,
    forceLocalTime: true,
    comment: 'pilot',
    zlib: {
      level: 2,
      flush: 2,
      finishFlush: 4,
      strategy: 1,
      memLevel: 5,
      windowBits: 13,
      chunkSize: 2048,
    },
  },
  useStyles: true,
  useSharedStrings: true,
});

const rowsByKey = workbook.addWorksheet('Rows by key');
rowsByKey.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name', width: 32 },
  { header: 'Detail', key: 'etc' },
];
const firstRow: Excel.Row = rowsByKey.addRow({ id: 1, name: 'John Doe', etc: 'Detail 1' });
firstRow.commit();
const secondRow: Excel.Row = rowsByKey.addRow({ id: 2, name: 'Jane Doe', etc: 'Detail 2' });
secondRow.commit();
rowsByKey.commit();

const mergedRows = workbook.addWorksheet('Merged rows');
mergedRows.getCell('A1').font = { italic: true };
mergedRows.mergeCells('A1:B2');
mergedRows.getCell('A1').value = 'I am merged';
mergedRows.getCell('C1').value = 'I am not';
mergedRows.getCell('C2').value = 'Neither am I';
const mergedRow: Excel.Row = mergedRows.getRow(2);
mergedRow.commit();
mergedRows.commit();

const workbookCommit: Promise<void> = workbook.commit();
await workbookCommit;
