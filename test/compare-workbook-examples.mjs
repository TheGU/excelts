// ExcelJS 4.4.0 README, Create a Workbook through Worksheet Properties.
// Repeated example names are separated so the options can coexist in one file.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync, zipSync, strToU8 } from 'fflate';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];

const window = {
  x: 0,
  y: 0,
  width: 10000,
  height: 20000,
  firstSheet: 0,
  activeTab: 1,
  visibility: 'visible',
};
const times = {
  created: new Date(1985, 8, 30),
  modified: new Date('2024-02-29T12:00:00Z'),
  lastPrinted: new Date(2016, 9, 27),
};
function example(lib) {
  const book = new lib.Workbook();
  book.creator = 'Me';
  book.lastModifiedBy = 'Her';
  Object.assign(book, times);
  book.properties.date1904 = true;
  book.calcProperties.fullCalcOnLoad = true;
  book.views = [{ ...window }];
  const main = book.addWorksheet('My Sheet');
  main.getCell('A1').value = new Date('2024-01-01T00:00:00Z');
  book.addWorksheet('Red', { properties: { tabColor: { argb: 'FFFF0000' } } });
  book.addWorksheet('Grid', { views: [{ showGridLines: false }] });
  book.addWorksheet('Frozen', { views: [{ state: 'frozen', xSplit: 1, ySplit: 1 }] });
  book.addWorksheet('Header', {
    headerFooter: { firstHeader: 'Hello Exceljs', firstFooter: 'Hello World' },
  });
  book.addWorksheet('Paper', { pageSetup: { paperSize: 9, orientation: 'landscape' } });
  const props = book.addWorksheet('Properties', { properties: { tabColor: { argb: 'FF00FF00' } } });
  props.properties.outlineLevelCol = 2;
  props.properties.defaultRowHeight = 15;
  for (const state of ['visible', 'hidden', 'veryHidden']) {
    props.state = state;
    assert.equal(props.state, state);
  }
  const removed = book.addWorksheet('Removed');
  book.removeWorksheet(removed.id);
  assert.equal(book.getWorksheet(removed.id), undefined);
  return book;
}
function check(book) {
  assert.equal(book.creator, 'Me');
  assert.equal(book.lastModifiedBy, 'Her');
  for (const [key, date] of Object.entries(times)) assert.deepEqual(book[key], date, key);
  assert.equal(book.properties.date1904, true);
  assert.deepEqual(book.views, [window]);
  const names = ['My Sheet', 'Red', 'Grid', 'Frozen', 'Header', 'Paper', 'Properties'];
  const visited = [];
  book.eachSheet((sheet, id) => {
    assert.equal(sheet, book.getWorksheet(id));
    assert.equal(sheet, book.getWorksheet(sheet.name));
    visited.push(sheet.name);
  });
  assert.deepEqual(visited, names);
  assert.equal(book.getWorksheet(1), book.worksheets[0]);
  assert.equal(book.getWorksheet('Removed'), undefined);
  assert.deepEqual(
    book.getWorksheet('My Sheet').getCell('A1').value,
    new Date('2024-01-01T00:00:00Z'),
  );
  assert.equal(book.getWorksheet('Red').properties.tabColor.argb, 'FFFF0000');
  assert.equal(book.getWorksheet('Grid').views[0].showGridLines, false);
  const panes = book.getWorksheet('Frozen').views[0];
  assert.deepEqual([panes.state, panes.xSplit, panes.ySplit], ['frozen', 1, 1]);
  const header = book.getWorksheet('Header').headerFooter;
  assert.deepEqual([header.firstHeader, header.firstFooter], ['Hello Exceljs', 'Hello World']);
  const paper = book.getWorksheet('Paper').pageSetup;
  assert.deepEqual([paper.paperSize, paper.orientation], [9, 'landscape']);
  const props = book.getWorksheet('Properties');
  assert.equal(props.state, 'veryHidden');
  assert.equal(props.properties.tabColor.argb, 'FF00FF00');
  assert.equal(props.properties.outlineLevelCol, 2);
  assert.equal(props.properties.defaultRowHeight, 15);
}

for (const lib of libraries) {
  const book = example(lib);
  check(book);
  assert.equal(book.calcProperties.fullCalcOnLoad, true);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/workbook.xml']);
  assert.doesNotMatch(xml, /<workbookView\b[^>]*\bvisibility=/);
  assert.match(xml, /<calcPr\b[^>]*\bfullCalcOnLoad="1"/);
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(bytes);
    check(copy);
    assert.equal(copy.calcProperties.fullCalcOnLoad, reader === ExcelTS ? true : undefined);
  }
  const writer = new lib.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('sheet', { properties: { outlineLevelCol: 1 } });
  sheet.addRow([1]).commit();
  await writer.commit();
  const streamBytes = writer.stream.read();
  for (const reader of libraries) {
    const copy = await new reader.Workbook().xlsx.load(streamBytes);
    assert.equal(copy.getWorksheet('sheet').properties.outlineLevelCol, 1);
  }
}

// The README contains a seven-digit color that ExcelJS emits verbatim.
const invalid = { properties: { tabColor: { argb: 'FFC0000' } } };
const reference = new ExcelJS.Workbook();
reference.addWorksheet('Red', invalid);
assert.match(
  strFromU8(unzipSync(await reference.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']),
  /<tabColor rgb="FFC0000"/,
);
assert.throws(() => new ExcelTS.Workbook().addWorksheet('Red', invalid), /eight hexadecimal ARGB/);

// A missing list, an empty view record and partial dimensions have distinct defaults.
for (const input of [
  [],
  [{}],
  [{ width: 0, height: 0 }],
  [{ activeTab: 0, firstSheet: 0, visibility: 'hidden' }],
]) {
  const outputs = [];
  for (const lib of libraries) {
    const book = new lib.Workbook();
    book.views = structuredClone(input);
    book.addWorksheet('View');
    const bytes = await book.xlsx.writeBuffer();
    const parts = unzipSync(bytes);
    const xml = strFromU8(parts['xl/workbook.xml']);
    assert.equal(xml.includes('<bookViews>'), input.length > 0);
    for (const reader of libraries)
      outputs.push((await new reader.Workbook().xlsx.load(bytes)).views ?? []);
    if (input.length) {
      parts['xl/workbook.xml'] = strToU8(xml.replace(/<workbookView\b[^>]*\/>/, '<workbookView/>'));
      const empty = zipSync(parts);
      for (const reader of libraries)
        assert.deepEqual((await new reader.Workbook().xlsx.load(empty)).views, [
          { x: 0, y: 0, width: 25000, height: 10000, visibility: 'visible' },
        ]);
    }
  }
  for (const views of outputs) assert.deepEqual(views, outputs[0]);
}
// Configured strings are accepted by both declarations. XLSX defines three
// window states. ExcelJS also forwards unrecognized tokens verbatim.
const states = ['visible', 'hidden', 'veryHidden'];
let windowTransfers = 0;
for (const Writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming ? new Writer.stream.xlsx.WorkbookWriter() : new Writer.Workbook();
    book.addWorksheet('Windows').addRow([1]);
    book.views = states.map(() => ({ visibility: 'visible' }));
    states.forEach((value, index) => {
      book.views[index].visibility = value;
    });
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    for (const Reader of libraries) {
      const copy = await new Reader.Workbook().xlsx.load(bytes);
      assert.deepEqual(
        copy.views.map((view) => view.visibility),
        states,
      );
      windowTransfers++;
    }
  }
}
const arbitrary = new ExcelJS.Workbook();
arbitrary.addWorksheet('Windows');
arbitrary.views = [{ visibility: 'other' }];
const unknown = await arbitrary.xlsx.writeBuffer();
assert.equal((await new ExcelJS.Workbook().xlsx.load(unknown)).views[0].visibility, 'other');
const strict = new ExcelTS.Workbook();
strict.addWorksheet('Original');
const lenient = await new ExcelTS.Workbook().xlsx.load(unknown);
assert.equal(lenient.getWorksheet().name, 'Windows');
assert.notEqual(lenient.views[0]?.visibility, 'other');
strict.views = [{ visibility: 'other' }];
await assert.rejects(strict.xlsx.writeBuffer(), /visibility/);
console.log(`Verified the three workbook visibility settings across ${windowTransfers} transfers`);
console.log(
  'Checked 11 README blocks, both document and stream transfers, four window cases and the invalid color',
);
