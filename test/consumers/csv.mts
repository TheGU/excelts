import Excel from 'exceljs';

const workbook = new Excel.Workbook();
const parser: Partial<Excel.FastCsvParserOptionsArgs> = {
  delimiter: ';',
  encoding: 'utf16le',
  trim: true,
  skipLines: 1,
  ignoreEmpty: true,
};
const input: Partial<Excel.CsvReadOptions> = {
  sheetName: 'History',
  dateFormats: [
    'DD MMM YYYY h:mm A',
    'YYYY-MM-DD',
    'MM-DD',
    'HH:mm',
    'YYYY [Q]',
    'YYYY-MM-DD HH:mm:ss.SSS',
  ],
  parserOptions: parser,
};
const asText: Partial<Excel.CsvReadOptions> = {
  map(value, index) {
    return index ? Number(value) : String(value);
  },
};
if (asText.map) void asText.map('001', 0);
const report: Excel.Worksheet = await workbook.csv.readFile('history.csv', input);
report.fillFormula('D2:E3', 'SUM($A:B,$1:2)', (row, column) => row * column);
report.fillFormula('F2:G3', 'D2*2', [
  [1, 2],
  [3, 4],
]);
const formatter: Partial<Excel.FastCsvFormatterOptionsArgs> = {
  quoteColumns: [true, false, false],
  includeEndRowDelimiter: true,
  writeBOM: true,
};
const output: Partial<Excel.CsvWriteOptions> = {
  sheetName: report.name,
  dateFormat: 'YYYY-MM-DD[T]HH:mm:ss[Z]',
  dateUTC: true,
  encoding: 'utf8',
  formatterOptions: formatter,
};
const bytes: Excel.Buffer = await workbook.csv.writeBuffer(output);
void bytes.byteLength;
await workbook.csv.writeFile('export.csv', {
  ...output,
  map(value, index) {
    return index === 0 ? String(value) : value;
  },
});

// Consumers can store an ExcelJS formatter and call the transform directly.
const identity: Partial<Excel.FastCsvFormatterOptionsArgs> = { transform: (row) => row };
if (identity.transform) {
  const direct = identity.transform(['sku', 'quantity']);
  identity.transform(direct, (error, row) => void [error, row]);
  identity.transform({ sku: 'ABC' });
  identity.transform([['sku', 'ABC']]);
}
await workbook.csv.writeBuffer({ formatterOptions: identity });

void new Blob([await workbook.csv.writeBuffer()]);
