import { storedCell, storedRow } from './sparse-handles.mjs';
import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { Writable } from 'node:stream';

const text = async (book, options) => new TextDecoder().decode(await book.csv.writeBuffer(options));

test('CSV expands horizontal and vertical merges in row order without allocating worksheet handles', async () => {
  const book = new Workbook(),
    s = book.addWorksheet();
  s.getCell('A1').value = 'a,b';
  s.getCell('E2').value = 0;
  s.getCell('D4').value = false;
  s.mergeCells('E2:F4');
  s.mergeCells('A1:B3');
  s.mergeCells('D4:D5');
  s.getCell('A7').value = 'end';
  const expected = [
    '"a,b","a,b"',
    '"a,b","a,b",,,0,0',
    '"a,b","a,b",,,0,0',
    ',,,false,0,0',
    ',,,false',
    '',
    'end',
  ];
  assert.equal(await text(book), expected.join('\n'));
  assert.equal(storedRow(s, 3), undefined);
  assert.equal(storedRow(s, 5), undefined);
  assert.equal(storedCell(s, 'B1'), undefined);
  assert.equal(s.getCell('F3').value, 0);
  assert.equal(await text(book, { includeEmptyRows: false }), expected.filter(Boolean).join('\n'));
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(await text(copy), expected.join('\n'));
});

test('blank masters, sparse gaps and callbacks follow ExcelJS CSV field positions', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.mergeCells('B2:D3');
  sheet.getCell('A5').value = 'next';
  const called = [];
  const output = await text(book, {
    map: (v, i) => {
      called.push([v, i]);
      return v ?? 'blank';
    },
    formatterOptions: { transform: async (row) => row },
  });
  assert.equal(output, '\n,,blank,blank\n,blank,blank,blank\n\nnext');
  assert.deepEqual(called, [
    [null, 2],
    [null, 3],
    [null, 1],
    [null, 2],
    [null, 3],
    ['next', 0],
  ]);
  assert.equal(await text(book, { includeEmptyRows: false }), ',,,\n,,,\nnext');
});

test('merged dates are independent during mapping, formula escaping applies to each follower', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('A1').value = new Date('2020-01-01T00:00:00Z');
  sheet.mergeCells('A1:B1');
  sheet.getCell('A2').value = '=SUM(A1)';
  sheet.mergeCells('A2:B2');
  assert.equal(
    await text(book, {
      escapeFormulas: true,
      map(v) {
        if (!(v instanceof Date)) return v;
        const year = v.getUTCFullYear();
        v.setUTCFullYear(1999);
        return year;
      },
    }),
    "2020,2020\n'=SUM(A1),'=SUM(A1)",
  );
  assert.equal(sheet.getCell('A1').value.getUTCFullYear(), 2020);
});

test('merge expansion budgets reject amplification before any output is sent', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.getCell('A1').value = '李';
  sheet.mergeCells('A1:B2');
  assert.equal(await text(book, { maxMergedCells: 4, maxMergedBytes: 9 }), '李,李\n李,李');
  await assert.rejects(text(book, { maxMergedCells: 3 }), /merged cell/i);
  await assert.rejects(text(book, { maxMergedBytes: 8 }), /merged byte/i);
  await assert.rejects(text(book, { maxMergedBytes: -1 }), RangeError);
  sheet.unMergeCells('A1:B2');
  sheet.mergeCells('A1:XFD1048576');
  let writes = 0;
  const target = new Writable({
    write(_data, _enc, done) {
      writes++;
      done();
    },
  });
  await assert.rejects(book.csv.write(target), RangeError);
  assert.equal(writes, 0);
  assert.equal(storedRow(sheet, 1048576), undefined);
});

test('merge limits count leading fields once per affected row and exclude ordinary rows', async () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow(['ordinary']);
  assert.equal(await text(book, { maxMergedCells: 0, maxMergedBytes: 0 }), 'ordinary');
  sheet.mergeCells('B2:C2');
  sheet.mergeCells('E2:F2');
  assert.equal(await text(book, { maxMergedCells: 6, maxMergedBytes: 0 }), 'ordinary\n,,,,,');
  await assert.rejects(text(book, { maxMergedCells: 5 }), /merged cell/i);
  sheet.mergeCells('XFD3:XFD22');
  await assert.rejects(text(book, { maxMergedCells: 250_000 }), /merged cell/i);
  assert.equal(storedRow(sheet, 22), undefined);
  sheet.mergeCells('A30:XFD400');
  await assert.rejects(text(book), /merged cell/i);
});

test('merged byte limits and all date fields use the same CSV format snapshot', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').value = new Date('2024-07-10T15:24:17Z');
  sheet.mergeCells('A1:C1');
  const trace = [];
  const options = {
    get dateFormat() {
      trace.push('format');
      return trace.length === 1 ? 'YYYY' : 'YYYY-MM-DD';
    },
    get dateUTC() {
      trace.push('UTC');
      return true;
    },
    get map() {
      trace.push('map');
      return undefined;
    },
    maxMergedBytes: 8,
  };
  assert.equal(await text(book, options), '2024,2024,2024');
  assert.deepEqual(trace, ['format', 'UTC', 'map']);
  trace.length = 0;
  options.maxMergedBytes = 7;
  await assert.rejects(text(book, options), /merged byte/i);
  assert.deepEqual(trace, ['format', 'UTC', 'map']);
});
