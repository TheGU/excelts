import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { Workbook, stream } from 'excelts';

const rels = 'xl/_rels/workbook.xml.rels';
const first = 'xl/worksheets/sheet1.xml';
async function source() {
  const book = new Workbook();
  for (const name of ['First', 'Second', 'Third']) book.addWorksheet(name).addRow([name]);
  const files = unzipSync(await book.xlsx.writeBuffer());
  const order = [
    'xl/workbook.xml',
    'xl/sharedStrings.xml',
    first,
    'xl/worksheets/sheet2.xml',
    'xl/styles.xml',
    rels,
    'xl/worksheets/sheet3.xml',
  ];
  return { ...Object.fromEntries(order.map((name) => [name, files[name]])), ...files };
}
const input = (files) => Readable.from([zipSync(files)]);
const reader = (files, options = {}) =>
  new stream.xlsx.WorkbookReader(input(files), { entries: 'emit', ...options });

test('late workbook relationships hold earlier sheets in ZIP order while later sheets stream first', async () => {
  const book = reader(await source());
  const events = [];
  book.on('entry', ({ type, id }) => events.push([type, id, !!book.workbookRels]));
  const rows = [];
  for await (const sheet of book) {
    for await (const row of sheet) rows.push([sheet.id, sheet.name, row.getCell('A').value]);
  }
  assert.deepEqual(events, [
    ['workbook', undefined, false],
    ['shared-strings', undefined, false],
    ['styles', undefined, false],
    ['worksheet', '3', true],
    ['worksheet', '1', true],
    ['worksheet', '2', true],
  ]);
  assert.deepEqual(rows, [
    [3, 'Third', 'Third'],
    [1, 'First', 'First'],
    [2, 'Second', 'Second'],
  ]);
});

test('ignored sheets still emit entries when their dependencies become available', async () => {
  const book = reader(await source(), { worksheets: 'ignore' });
  const emitted = [];
  book.on('entry', (entry) => {
    if (entry.type === 'worksheet') emitted.push(entry.id);
  });
  book.on('worksheet', () => assert.fail('ignored worksheet'));
  await book.read();
  assert.deepEqual(emitted, ['3', '1', '2']);
});

test('cancelling before relationships discards pending sheets and resets delivery on reuse', async () => {
  const files = await source();
  const controller = new AbortController();
  const book = reader(files, { signal: controller.signal });
  const names = [];
  book.on('worksheet', (sheet) => names.push(sheet.name));
  book.on('entry', ({ type }) => {
    if (type === 'styles') controller.abort();
  });
  await assert.rejects(book.read(), { code: 'ABORTED' });
  assert.deepEqual(names, []);
  assert.equal(book.workbookRels, undefined);
  await book.read(input(files), {});
  assert.deepEqual(names, ['Third', 'First', 'Second']);
  assert.ok(book.workbookRels.length);
  const next = book.parse(input(files), { sharedStrings: 'emit' });
  assert.equal((await next.next()).value.eventType, 'shared-strings');
  await next.return();
  assert.equal(book.workbookRels, undefined);
});

test('preflight rejects invalid late relationships before announcing any entries', async () => {
  const files = await source();
  files[rels] = strToU8('<broken/>');
  const book = reader(files);
  book.on('entry', () => assert.fail('unvalidated relationship table'));
  await assert.rejects(book.read(), { name: 'XlsxReadError' });
  assert.equal(book.workbookRels, undefined);
});

test('option lists match ExcelJS enumeration order and cannot change validation', () => {
  const Reader = stream.xlsx.WorkbookReader;
  const expected = {
    worksheets: ['emit', 'ignore'],
    sharedStrings: ['cache', 'emit', 'ignore'],
    hyperlinks: ['cache', 'emit', 'ignore'],
    styles: ['cache', 'ignore'],
    entries: ['emit', 'ignore'],
  };
  assert.deepEqual(Reader.Options, expected);
  assert.deepEqual(Object.keys(new Reader('report.xlsx').options), Object.keys(expected));
  assert.throws(() => Reader.Options.hyperlinks.push('other'), TypeError);
  assert.throws(() => new Reader('report.xlsx', { hyperlinks: 'other' }), RangeError);
});
