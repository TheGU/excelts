// ExcelJS 4.4.0 README, Page Setup and Headers and Footers.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';
import { unzipSync, strFromU8 } from 'fflate';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
const blank = {
  differentFirst: false,
  differentOddEven: false,
  oddHeader: null,
  oddFooter: null,
  evenHeader: null,
  evenFooter: null,
  firstHeader: null,
  firstFooter: null,
};
const first = { firstHeader: 'Hello Exceljs', firstFooter: 'Hello World' };
const headers = {
  ...first,
  differentFirst: true,
  oddFooter: '&Lexceljs&C&F&RPage &P',
  oddHeader: '&C&KCCCCCC&"Aril"52 exceljs',
  differentOddEven: true,
  evenHeader: '&C&A',
  evenFooter: '&L&D &T&C&B&I&U&R&P/&N',
};
const margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 };
const single = 'A1:G20';
const multiple = 'A1:G10&&A11:G20';
const titles = { printTitlesRow: '1:3', printTitlesColumn: 'A:C' };
const landscape = { paperSize: 9, orientation: 'landscape' };
const fit = { fitToPage: true, fitToHeight: 5, fitToWidth: 7 };
const settings = {
  ...landscape,
  horizontalDpi: 300,
  verticalDpi: 600,
  pageOrder: 'overThenDown',
  blackAndWhite: true,
  draft: true,
  cellComments: 'atEnd',
  errors: 'dash',
  scale: 125,
  fitToWidth: 2,
  fitToHeight: 3,
  showRowColHeaders: true,
  showGridLines: true,
  firstPageNumber: 4,
  horizontalCentered: true,
  verticalCentered: true,
};
// All 16 README commands plus literal ampersands and escaped XML text.
// &G is a placeholder. Neither fixture embeds header artwork.
const commands = '&L&G &A &F&C&"Arial"&12&K336699&BReport&B &I&&&I &U<sales>&U&R&D &T &P of &N';
const footers = ['Page &P of &N', '&LPage &P of &N', headers.oddFooter, commands];

function checkFields(actual, expected) {
  for (const [key, value] of Object.entries(expected)) assert.deepEqual(actual[key], value, key);
}

for (const writer of libraries) {
  const book = new writer.Workbook();
  const report = book.addWorksheet('Report', {
    pageSetup: { ...landscape },
    headerFooter: { ...first },
  });
  assert.deepEqual(report.headerFooter, { ...blank, ...first });
  report.pageSetup.margins = { ...margins };
  report.pageSetup.printArea = single;
  Object.assign(report.pageSetup, titles);
  Object.assign(report.headerFooter, headers);
  const options = book.addWorksheet('Options', { pageSetup: { ...settings } });
  assert.deepEqual(options.headerFooter, blank);
  checkFields(options.pageSetup, { ...settings, fitToPage: false });
  for (const sheet of book.worksheets) sheet.addRow([sheet.name]);
  for (const [i, footer] of footers.entries()) {
    report.headerFooter.oddFooter = footer;
    if (i > 0) report.pageSetup.printArea = multiple;
    const bytes = await book.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    const names = strFromU8(parts['xl/workbook.xml']);
    const count = writer === ExcelJS && i > 0 ? 2 : 1;
    assert.equal(names.match(/name="_xlnm.Print_Area"/g)?.length, count);
    assert.doesNotMatch(strFromU8(parts['xl/worksheets/sheet2.xml']), /<headerFooter\b/);
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      const sheet = copy.getWorksheet('Report');
      // ExcelJS only consumes the first reference of each Print_Area name.
      const printArea =
        i === 0 ? single : writer === ExcelTS && reader === ExcelJS ? 'A1:G10' : multiple;
      checkFields(sheet.pageSetup, { ...landscape, margins, ...titles, printArea });
      assert.deepEqual(sheet.headerFooter, { ...headers, oddFooter: footer });
      const other = copy.getWorksheet('Options');
      checkFields(other.pageSetup, { ...settings, fitToPage: false });
      assert.deepEqual(other.headerFooter, reader === ExcelJS ? null : {});
    }
  }
  const stream = new writer.stream.xlsx.WorkbookWriter();
  const streamHeaders = { ...first, oddHeader: commands };
  const sheet = stream.addWorksheet('Stream', {
    pageSetup: { ...fit },
    headerFooter: { ...streamHeaders },
  });
  assert.deepEqual(sheet.headerFooter, { ...blank, ...streamHeaders });
  checkFields(sheet.pageSetup, fit);
  sheet.addRow(['Page']).commit();
  await stream.commit();
  const bytes = stream.stream.read();
  for (const reader of libraries) {
    const copy = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet('Stream');
    checkFields(copy.pageSetup, fit);
    assert.deepEqual(copy.headerFooter, streamHeaders);
  }
}
console.log(
  'Checked both printing examples across 16 document and 4 stream transfers, including ExcelJS union handling',
);
