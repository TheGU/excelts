#!/usr/bin/env node
// Compare styles on streamed merged cells across row and workbook commits.
// Usage: node test/compare-stream-merge-styles.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = [ExcelJS, ...(ExcelTS ? [ExcelTS] : [])];
const label = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const addresses = ['B2', 'C2', 'D2', 'B3', 'C3', 'D3', 'B4', 'C4', 'D4'];

function styled(bytes) {
  const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/worksheets/sheet1.xml']);
  return [...xml.matchAll(/<c\b([^>]*\br="([A-Z]+\d+)"[^>]*)>/g)]
    .filter((m) => /\bs="[1-9]\d*"/.test(m[1]))
    .map((m) => m[2]);
}
function view(book) {
  const sheet = book.getWorksheet('Styles');
  return addresses.map((a) => {
    const c = sheet.getCell(a);
    return [a, c.numFmt, c.font?.bold, c.font?.italic, c.font?.underline, c.value ?? null];
  });
}

async function exercise(Writer, options) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: options.useStyles });
  const sheet = book.addWorksheet('Styles');
  sheet.getColumn(3).numFmt = '0.00';
  sheet.getRow(4).font = { bold: true };
  sheet.getCell('B2').value = 'label';
  sheet.getCell('B2').font = { italic: true };
  sheet.mergeCells('B2:D4');
  if (options.visit) sheet.getCell('C3');
  if (options.replace) {
    sheet.getCell('C3').style = { numFmt: '0.000', font: { underline: true } };
  }
  if (options.commit === 'staged') {
    sheet.getRow(1).commit();
    sheet.getRow(2).commit();
  } else if (options.commit === 'skip') sheet.getRow(4).commit();
  else if (options.commit === 'all') for (let n = 1; n <= 4; n++) sheet.getRow(n).commit();
  if (options.close === 'sheet') sheet.commit();
  await book.commit();
  const bytes = book.stream.read();
  assert.ok(bytes, `${label(Writer)} produced no archive`);
  return bytes;
}

const configurations = [];
for (const useStyles of [true, false])
  for (const commit of ['all', 'staged', 'skip', 'close'])
    for (const close of ['book', 'sheet'])
      for (const visit of [false, true])
        for (const replace of [false, true])
          configurations.push({ useStyles, commit, close, visit, replace });

let transfers = 0,
  secondReads = 0;
for (const options of configurations) {
  const expectedBytes = await exercise(ExcelJS, options);
  const expectedXml = styled(expectedBytes);
  const expectedView = view(await new ExcelJS.Workbook().xlsx.load(expectedBytes));
  const expectedSecond = await (
    await new ExcelJS.Workbook().xlsx.load(expectedBytes)
  ).xlsx.writeBuffer();
  const expectedSecondXml = styled(expectedSecond);
  const expectedSecondView = view(await new ExcelJS.Workbook().xlsx.load(expectedSecond));
  for (const Writer of libraries) {
    const bytes = await exercise(Writer, options);
    assert.deepEqual(styled(bytes), expectedXml, `${label(Writer)} XML ${JSON.stringify(options)}`);
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        view(loaded),
        expectedView,
        `${label(Reader)} read ${JSON.stringify(options)}`,
      );
      const second = await loaded.xlsx.writeBuffer();
      assert.deepEqual(
        styled(second),
        expectedSecondXml,
        `${label(Reader)} second XML ${JSON.stringify(options)}`,
      );
      for (const Next of libraries) {
        assert.deepEqual(
          view(await new Next.Workbook().xlsx.load(second)),
          expectedSecondView,
          `${label(Next)} second read ${JSON.stringify(options)}`,
        );
        secondReads++;
      }
      transfers++;
    }
  }
}
console.log(
  `Verified ${configurations.length} streaming configurations, ${transfers} transfers and ${secondReads} second reads.`,
);
