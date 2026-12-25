import * as Excel from 'exceljs';
import { PassThrough, Readable, type Stream, type Writable } from 'node:stream';

const workbook: Excel.Workbook = new Excel.Workbook();
const emptyAnchor: Excel.Anchor = new Excel.Anchor();
const objectAnchor: Excel.Anchor = new Excel.Anchor({ col: 1, row: 2 });

const writer: Excel.stream.xlsx.WorkbookWriter = new Excel.stream.xlsx.WorkbookWriter({
  stream: new PassThrough(),
  filename: 'unused.xlsx',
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

// Exercise all seven document I/O examples using their declared return types.
const document = new Excel.Workbook();
const outputBytes: Excel.Buffer = await document.xlsx.writeBuffer();
const fileWrite: Promise<void> = document.xlsx.writeFile('example.xlsx');
const streamWrite: Promise<void> = document.xlsx.write(new PassThrough());
const fromFile: Excel.Workbook = await new Excel.Workbook().xlsx.readFile('example.xlsx');
const fromStream: Excel.Workbook = await new Excel.Workbook().xlsx.read(
  Readable.from([outputBytes]),
);
const fromBuffer: Excel.Workbook = await new Excel.Workbook().xlsx.load(outputBytes);
const selective: Excel.Workbook = await new Excel.Workbook().xlsx.load(outputBytes, {
  ignoreNodes: ['dataValidations'],
});
void [fileWrite, streamWrite, fromFile, fromStream, fromBuffer, selective];

// The base Node Stream type leaves the direction unspecified.
function forwardStreams(
  book: Excel.Workbook,
  source: Readable,
  destination: Writable,
  xlsxRead?: Partial<Excel.XlsxReadOptions>,
  xlsxWrite?: Partial<Excel.XlsxWriteOptions>,
  csvRead?: Partial<Excel.CsvReadOptions>,
  csvWrite?: Partial<Excel.CsvWriteOptions>,
) {
  void book.xlsx.read(source, xlsxRead);
  void book.csv.read(source, csvRead);
  void book.xlsx.write(destination, xlsxWrite);
  void book.csv.write(destination, csvWrite);
}
void forwardStreams;

// Legacy callers sometimes erase the stream direction at an adapter boundary.
function forwardBaseStreams(
  book: Excel.Workbook,
  source: Stream,
  destination: Stream,
  xlsxRead?: Partial<Excel.XlsxReadOptions>,
  xlsxWrite?: Partial<Excel.XlsxWriteOptions>,
  csvRead?: Partial<Excel.CsvReadOptions>,
  csvWrite?: Partial<Excel.CsvWriteOptions>,
) {
  const direct: Excel.stream.xlsx.WorksheetReader = new Excel.stream.xlsx.WorksheetReader({
    workbook: book,
    id: 1,
    entry: source,
    options: { worksheets: 'emit' },
  });
  void direct;
  void book.xlsx.read(source);
  void book.xlsx.read(source, xlsxRead);
  void book.csv.read(source);
  void book.csv.read(source, csvRead);
  void book.xlsx.write(destination);
  void book.xlsx.write(destination, xlsxWrite);
  void book.csv.write(destination);
  void book.csv.write(destination, csvWrite);
}
void forwardBaseStreams;

// Written bytes annotated with the library's own type also fit Node calls.
const annotated: Excel.Buffer = await new Excel.Workbook().xlsx.writeBuffer();
void Buffer.from(annotated);
