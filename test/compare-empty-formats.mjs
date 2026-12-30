#!/usr/bin/env node
// Compare empty number format clears across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-empty-formats.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');

function populate(sheet) {
  sheet.getColumn(1).numFmt = '0.00';
  sheet.getCell('A1').numFmt = '';
  sheet.getRow(2).numFmt = '';
  sheet.getCell('A1').value = 12.5;
  sheet.getCell('A2').value = 13.5;
  sheet.getCell('B2').value = 14.5;
  sheet.getCell('C1').value = 45000;
  sheet.getCell('C1').numFmt = '';
  sheet.getCell('D1').value = new Date(Date.UTC(2023, 2, 15));
  sheet.getCell('D1').numFmt = '';
}

function checkLive(sheet, label) {
  assert.equal(sheet.getCell('A1').numFmt, '', `${label} explicit clear`);
  assert.equal(sheet.getCell('A1').model.style.numFmt, '', `${label} model explicit clear`);
  assert.equal(sheet.getCell('A1').value, 12.5, `${label} ordinary numeric`);
  assert.equal(
    sheet.getCell('A2').numFmt,
    '0.00',
    `${label} row clear preserves column inheritance`,
  );
  assert.equal(sheet.getCell('A2').value, 13.5, `${label} row numeric`);
  assert.equal(sheet.getCell('B2').numFmt, undefined, `${label} fresh ordinary cell`);
  assert.equal(sheet.getCell('C1').numFmt, '', `${label} second explicit clear`);
  assert.equal(sheet.getCell('D1').numFmt, '', `${label} date clear`);
}

function checkLoaded(sheet, label) {
  assert.equal(sheet.getCell('A1').value, 12.5, `${label} cleared ordinary number`);
  assert.equal(sheet.getCell('A1').numFmt, undefined, `${label} clear reloads undefined`);
  assert.equal(sheet.getCell('A2').value, 13.5, `${label} row numeric`);
  assert.equal(sheet.getCell('A2').numFmt, '0.00', `${label} column inheritance`);
  assert.equal(sheet.getCell('B2').numFmt, undefined, `${label} fresh ordinary cell`);
  assert.equal(sheet.getCell('C1').value, 45000, `${label} second numeric`);
  assert.equal(sheet.getCell('C1').numFmt, undefined, `${label} second clear`);
  assert.equal(sheet.getCell('D1').value.getTime(), Date.UTC(2023, 2, 15), `${label} date`);
  assert.equal(sheet.getCell('D1').numFmt, 'mm-dd-yy', `${label} date default`);
}

function fresh(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Formats');
  populate(sheet);
  checkLive(sheet, `${name(Library)} fresh`);
  return book;
}

async function streamBytes(Library) {
  const book = new Library.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Formats');
  populate(sheet);
  checkLive(sheet, `${name(Library)} streaming live`);
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

function freshInheritance(Library, axis) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Inheritance');
  const owner = axis === 'row' ? sheet.getRow(2) : sheet.getColumn(1);
  owner.numFmt = '0.00';
  const blank = sheet.getCell('A2');
  const existing = sheet.getCell(axis === 'row' ? 'C2' : 'A4');
  existing.value = 42;
  assert.equal(existing.numFmt, '0.00');
  assert.equal(blank.numFmt, '0.00');
  owner.numFmt = '';
  assert.equal(owner.numFmt, '');
  assert.equal(existing.numFmt, '');
  // Column setters skip rows without any values. Row setters visit every allocated cell.
  assert.equal(blank.numFmt, axis === 'row' ? '' : '0.00');
  const cell = sheet.getCell(axis === 'row' ? 'B2' : 'A3');
  assert.equal(cell.numFmt, undefined, `${name(Library)} fresh ${axis} clear inheritance`);
}

let modelTransfers = 0;
let documentReads = 0;
let streamingReads = 0;
let secondSaves = 0;
if (!referenceOnly) {
  for (const Library of libraries) {
    for (const stage of ['fresh', 'written', 'reloaded']) {
      const original = fresh(Library);
      const bytes = stage === 'fresh' ? undefined : await original.xlsx.writeBuffer();
      const source =
        stage === 'reloaded' ? await new Library.Workbook().xlsx.load(bytes) : original;
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(source.model);
        else
          target.addWorksheet('Formats').model = structuredClone(
            source.getWorksheet('Formats').model,
          );
        (stage === 'reloaded' ? checkLoaded : checkLive)(
          target.getWorksheet('Formats'),
          `${name(Library)} ${stage} ${kind} transfer`,
        );
        modelTransfers++;
      }
    }
  }
}

for (const Library of libraries)
  for (const axis of ['row', 'column']) freshInheritance(Library, axis);

for (const Writer of libraries) {
  for (const [source, bytes] of [
    [`${name(Writer)} document`, await fresh(Writer).xlsx.writeBuffer()],
    [`${name(Writer)} streaming`, await streamBytes(Writer)],
  ]) {
    for (const Reader of libraries) {
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      checkLoaded(loaded.getWorksheet('Formats'), `${source} -> ${name(Reader)}`);
      documentReads++;
      const streamReader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
        styles: 'cache',
        sharedStrings: 'cache',
      });
      const seen = [];
      for await (const sheet of streamReader) {
        for await (const row of sheet) {
          seen.push(row.number);
          if (row.number === 2) {
            assert.equal(row.getCell(1).numFmt, '0.00');
            assert.equal(row.getCell(2).numFmt, undefined);
            continue;
          }
          assert.equal(row.getCell(1).value, 12.5, `${source} -> ${name(Reader)} stream A1`);
          assert.equal(
            row.getCell(1).numFmt,
            undefined,
            `${source} -> ${name(Reader)} stream clear`,
          );
          assert.equal(row.getCell(3).value, 45000, `${source} -> ${name(Reader)} stream numeric`);
          assert.equal(
            row.getCell(4).value.getTime(),
            Date.UTC(2023, 2, 15),
            `${source} -> ${name(Reader)} stream date`,
          );
          assert.equal(
            row.getCell(4).numFmt,
            'mm-dd-yy',
            `${source} -> ${name(Reader)} stream date default`,
          );
        }
      }
      assert.deepEqual(seen, [1, 2]);
      streamingReads++;
      const saved = await loaded.xlsx.writeBuffer();
      for (const Final of libraries) {
        checkLoaded(
          (await new Final.Workbook().xlsx.load(saved)).getWorksheet('Formats'),
          `${source} -> ${name(Reader)} -> ${name(Final)} second save`,
        );
        secondSaves++;
      }
    }
  }
}
console.log(
  `Verified empty number format clears: ${modelTransfers} model transfers, ${documentReads} document reads, ${streamingReads} streaming reads, ${secondSaves} second saves, and fresh row/column inheritance.`,
);
