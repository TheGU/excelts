import * as Excel from 'exceljs';
import { PassThrough, Readable } from 'node:stream';

const workbook: Excel.Workbook = new Excel.Workbook();
const emptyAnchor: Excel.Anchor = new Excel.Anchor();
const objectAnchor: Excel.Anchor = new Excel.Anchor({ col: 1, row: 2 });

const writer: Excel.stream.xlsx.WorkbookWriter = new Excel.stream.xlsx.WorkbookWriter({
  stream: new PassThrough(),
});

const input = Readable.from([]);
const reader: Excel.stream.xlsx.WorkbookReader = new Excel.stream.xlsx.WorkbookReader(input, {});
for await (const worksheet of reader) {
  const typedWorksheet: Excel.stream.xlsx.WorksheetReader = worksheet;
  for await (const row of typedWorksheet) {
    const typedRow: Excel.Row = row;
    void typedRow.number;
  }
}

const worksheetReader: Excel.stream.xlsx.WorksheetReader = new Excel.stream.xlsx.WorksheetReader({
  workbook,
  id: 1,
  entry: Readable.from([]),
  options: {},
});
for await (const row of worksheetReader) {
  const typedRow: Excel.Row = row;
  void typedRow.number;
}

void [emptyAnchor.col, objectAnchor.row, writer, reader];
