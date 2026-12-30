// Usage: node test/compare-zero-panes.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const prefix = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push(await import('@thegu/excelts'));

const cases = [
  ['OmittedFrozen', { state: 'frozen' }],
  ['ZeroFrozen', { state: 'frozen', xSplit: 0, ySplit: 0, activeCell: 'C3' }],
  ['OmittedSplit', { state: 'split' }],
  ['ZeroSplit', { state: 'split', xSplit: 0, ySplit: 0, activeCell: 'C3' }],
  ['OneAxis', { state: 'frozen', ySplit: 2, activeCell: 'C3' }],
];
const defaults = {
  workbookViewId: 0,
  rightToLeft: false,
  showRuler: true,
  showRowColHeaders: true,
  showGridLines: true,
  zoomScale: 100,
  zoomScaleNormal: 100,
};

async function write(Writer, streaming) {
  const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
  for (const [name, view] of cases) {
    const sheet = book.addWorksheet(name, { views: [{ ...view }] });
    sheet.getCell('C3').value = name;
    if (streaming) sheet.commit();
  }
  if (!streaming) return book.xlsx.writeBuffer();
  await book.commit();
  return book.stream.read();
}

let transfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const bytes = await write(Writer, streaming);
    const archive = unzipSync(bytes);
    for (const [i, [, view]] of cases.entries()) {
      const xml = strFromU8(archive[`xl/worksheets/sheet${i + 1}.xml`]);
      if (view.state === 'frozen') {
        assert.match(xml, /<pane\b[^>]*activePane="bottomLeft"[^>]*state="frozen"/);
        assert.match(xml, /<selection\b[^>]*pane="bottomLeft"/);
      } else assert.match(xml, /<pane\/>/);
      assert.doesNotMatch(xml, /[xy]Split="0"/);
    }
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      for (const [name, view] of cases) {
        const sheet = loaded.getWorksheet(name);
        const position =
          view.state === 'frozen'
            ? { topLeftCell: view.ySplit ? 'A3' : 'A1' }
            : { activePane: 'topLeft', topLeftCell: undefined };
        assert.deepEqual(
          sheet.views,
          [{ ...defaults, xSplit: 0, ySplit: 0, ...view, ...position }],
          name,
        );
        assert.equal(sheet.getCell('C3').value, name);
        transfers++;
      }
    }
  }
}
console.log(`Checked zero-offset pane XML and ${transfers} document reader results`);
