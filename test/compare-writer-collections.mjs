// Compare streaming workbook shared strings and comment references.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function verify(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useSharedStrings: true });
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const strings = book.sharedStrings;
  assert.equal(strings.count, 0);
  assert.equal(strings.totalRefs, 0);
  assert.deepEqual(strings.values, []);
  assert.equal(strings.getString(0), undefined);
  assert.equal(strings.add('direct'), 0);
  assert.equal(strings.add('direct'), 0);
  assert.equal(strings.add('other'), 1);
  assert.equal(strings.count, 2);
  assert.equal(strings.totalRefs, 3);
  assert.deepEqual(strings.values, ['direct', 'other']);
  assert.equal(strings.getString(1), 'other');

  first.addRow(['alpha', 'repeated']).commit();
  first.useSharedStrings = false;
  first.addRow(['repeated', 'inline override']).commit();
  first.useSharedStrings = true;
  assert.equal(book.commentRefs.length, 0);
  first.addRow([1]).getCell(1).note = 'First note';
  first.getRow(3).commit();
  assert.equal(book.commentRefs.length, 1);
  first.addRow([2]).getCell(1).note = 'Repeated note';
  first.getRow(4).commit();
  assert.equal(book.commentRefs.length, 1, 'later notes on a sheet reuse its comment pair');
  second.addRow(['beta']).commit();
  second.addRow([3]).getCell(1).note = 'Second note';
  second.getRow(2).commit();
  assert.deepEqual(book.commentRefs, [
    { commentName: 'comments1', vmlDrawing: 'vmlDrawing1' },
    { commentName: 'comments2', vmlDrawing: 'vmlDrawing2' },
  ]);
  assert.equal(book.sharedStrings.count, 5);
  assert.equal(book.sharedStrings.totalRefs, 6);
  assert.deepEqual(book.sharedStrings.values, ['direct', 'other', 'alpha', 'repeated', 'beta']);

  await book.commit();
  const data = book.stream.read();
  const files = unzipSync(data);
  const xml = (path) => strFromU8(files[path]);
  assert.match(xml('xl/workbook.xml'), /name="First"/);
  assert.match(xml('xl/workbook.xml'), /name="Second"/);
  assert.ok(files['xl/sharedStrings.xml']);
  const shared = xml('xl/sharedStrings.xml');
  // ExcelJS serializes the unique count twice. ExcelTS keeps total references.
  assert.match(
    shared,
    Writer === ExcelJS ? /count="5" uniqueCount="5"/ : /count="6" uniqueCount="5"/,
  );
  for (const value of ['direct', 'other', 'alpha', 'repeated', 'beta'])
    assert.ok(shared.includes(value));
  assert.ok(!shared.includes('inline override'));
  assert.match(xml('xl/worksheets/sheet1.xml'), /t="s"/);
  assert.match(xml('xl/worksheets/sheet2.xml'), /t="s"/);
  assert.ok(files['xl/comments1.xml']);
  assert.ok(files['xl/comments2.xml']);
  assert.ok(files['xl/drawings/vmlDrawing1.vml']);
  assert.ok(files['xl/drawings/vmlDrawing2.vml']);
  const rels =
    xml('xl/worksheets/_rels/sheet1.xml.rels') + xml('xl/worksheets/_rels/sheet2.xml.rels');
  assert.match(rels, /comments1\.xml/);
  assert.match(rels, /comments2\.xml/);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    assert.equal(copy.getWorksheet('First').getCell('A1').value, 'alpha');
    assert.equal(copy.getWorksheet('First').getCell('B1').value, 'repeated');
    assert.equal(copy.getWorksheet('First').getCell('A2').value, 'repeated');
    assert.equal(copy.getWorksheet('First').getCell('B2').value, 'inline override');
    assert.equal(copy.getWorksheet('Second').getCell('A1').value, 'beta');
    assert.ok(JSON.stringify(copy.getWorksheet('First').getCell('A3').note).includes('First note'));
    assert.ok(
      JSON.stringify(copy.getWorksheet('First').getCell('A4').note).includes('Repeated note'),
    );
    assert.ok(
      JSON.stringify(copy.getWorksheet('Second').getCell('A2').note).includes('Second note'),
    );
  }
}

for (const Writer of libraries) await verify(Writer, libraries);
console.log(
  `Verified streaming writer collections and ${libraries.length ** 2} writer-reader transfers`,
);
