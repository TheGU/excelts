#!/usr/bin/env node
// Compare streaming column capture with ExcelJS 4.4.0.
// Usage: node test/compare-column-capture.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];

const initial = { width: 12, outlineLevel: 1, numFmt: '0.00' };
const edited = { width: 24, hidden: true, outlineLevel: 2, numFmt: '0.000' };

async function make(Writer, scenario) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Columns');
  const column = sheet.getColumn(1);
  Object.assign(column, initial);
  if (scenario !== 'empty') {
    const row = sheet.addRow(scenario === 'blank' ? [] : [1]);
    if (scenario !== 'pending') row.commit();
    Object.assign(column, edited);
    if (scenario === 'pending') row.commit();
    sheet.addRow([2]);
  }
  await book.commit();
  return book.stream.read();
}

let transfers = 0;
for (const Writer of libraries) {
  for (const scenario of ['pending', 'committed', 'blank', 'empty']) {
    const data = await make(Writer, scenario);
    const empty = scenario === 'empty';
    const expected = scenario === 'pending' ? edited : initial;
    const xml = new TextDecoder().decode(unzipSync(data)['xl/worksheets/sheet1.xml']);
    const col = xml.match(/<col\b[^>]*>/)?.[0];
    if (empty) assert.equal(col, undefined);
    else {
      assert.ok(col?.includes(`width="${expected.width}"`), scenario);
      assert.ok(col.includes(`outlineLevel="${expected.outlineLevel}"`), scenario);
      assert.equal(col.includes('hidden="1"'), !!expected.hidden, scenario);
      assert.match(col, /style="[1-9]\d*"/);
    }
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(data);
      const sheet = loaded.getWorksheet('Columns');
      const column = sheet.getColumn(1);
      assert.equal(column.width, empty ? undefined : expected.width, scenario);
      assert.equal(column.numFmt, empty ? undefined : expected.numFmt, scenario);
      assert.equal(column.outlineLevel, empty ? 0 : expected.outlineLevel, scenario);
      assert.equal(column.hidden, !!expected.hidden, scenario);
      assert.equal(sheet.getCell('A1').value, empty || scenario === 'blank' ? null : 1);
      assert.equal(sheet.getCell('A2').value, empty ? null : 2);
      assert.equal(sheet.getCell('A1').numFmt, column.numFmt);
      assert.equal(sheet.getCell('A2').numFmt, empty ? undefined : edited.numFmt);
      transfers++;
    }
  }
}
console.log(`Verified ${transfers} column capture reader transfers and XML snapshots`);
