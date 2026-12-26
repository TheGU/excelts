import test from 'node:test';
import assert from 'node:assert/strict';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ModelContainer, Workbook, XlsxReadError } from 'excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { report, editedReport, datedReport, snapshot } from './fixture.mjs';
import { orderReport } from '../examples/report.mjs';

test('load snapshots inputs, replaces workbook state and preserves tab order and dates', async () => {
  for (const source of [
    report(Workbook),
    editedReport(Workbook),
    datedReport(Workbook, true),
    datedReport(Workbook, false),
  ]) {
    const dest = new Workbook();
    dest.addWorksheet('discard');
    const bytes = await source.xlsx.writeBuffer();
    const pending = dest.xlsx.load(bytes);
    bytes.fill(0);
    assert.equal(await pending, dest);
    assert.deepEqual(snapshot(dest), snapshot(source));
    assert.equal(dest.properties.date1904, source.properties.date1904);
    assert.deepEqual(
      snapshot(await new Workbook().xlsx.load((await dest.xlsx.writeBuffer()).buffer)),
      snapshot(dest),
    );
  }
});

test('formatted report survives load, editing and second read', async () => {
  const source = orderReport();
  const book = await new Workbook().xlsx.load(await source.xlsx.writeBuffer());
  const orders = book.getWorksheet('Orders');
  assert.equal(orders.getCell('E1').master.address, 'A1');
  assert.equal(orders.getCell('A1').font.bold, true);
  assert.equal(orders.getCell('A4').fill.fgColor.argb, 'FF087468');
  assert.equal(orders.getCell('E10').result, 641.75);
  assert.equal(orders.getCell('A12').hyperlink, 'https://github.com/TheGU/excelts');
  assert.deepEqual(orders.views, [
    {
      ...source.getWorksheet('Orders').views[0],
      xSplit: 0,
      topLeftCell: 'A5',
      workbookViewId: 0,
      rightToLeft: false,
      showRuler: true,
      showRowColHeaders: true,
      showGridLines: true,
      zoomScale: 100,
      zoomScaleNormal: 100,
    },
  ]);
  assert.equal(orders.getColumn(1).width, source.getWorksheet('Orders').getColumn(1).width);
  assert.equal(orders.getRow(1).height, source.getWorksheet('Orders').getRow(1).height);
  orders.getCell('E10').value = 1;
  const again = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().getCell('E1').master.address, 'A1');
  assert.deepEqual(snapshot(again), snapshot(book));
});

const path = 'xl/worksheets/sheet1.xml';
function change(bytes, name, before, after) {
  const files = unzipSync(bytes);
  const xml = strFromU8(files[name]);
  assert.ok(xml.includes(before));
  files[name] = strToU8(xml.replace(before, after));
  return zipSync(files);
}

test('read errors are typed and private, including a late failure on the second sheet', async () => {
  const source = report(Workbook);
  const bytes = await source.xlsx.writeBuffer();
  const old = source.getWorksheet();
  for (const [name, before, after] of [
    [path, 'r="A1"', 'r="privateMarker"'],
    [path, 'r="B1"', 'r="B2"'],
    [path, 'r="B1"', 's="privateMarker" r="B1"'],
    [path, '<v>0</v>', '<v>999</v>'],
    ['xl/worksheets/sheet2.xml', '</row>', '</privateMarker>'],
    ['xl/workbook.xml', 'sheetId="2"', 'sheetId="1"'],
    ['xl/_rels/workbook.xml.rels', 'worksheets/sheet1.xml', '../../privateMarker'],
    ['xl/_rels/workbook.xml.rels', 'worksheets/sheet1.xml', 'worksheets/sheet2.xml'],
  ]) {
    await assert.rejects(
      source.xlsx.load(change(bytes, name, before, after)),
      (e) => e instanceof XlsxReadError && !e.message.includes('privateMarker'),
    );
    assert.equal(source.getWorksheet(), old);
  }
  // The part names still identify the workbook and its sheets.
  for (const edit of [
    ['[Content_Types].xml', '.worksheet+xml', '.privateMarker+xml'],
    ['_rels/.rels', 'Target="xl/workbook.xml"', 'Target="../privateMarker"'],
  ])
    assert.deepEqual(
      snapshot(await new Workbook().xlsx.load(change(bytes, ...edit))),
      snapshot(source),
    );
});

test('workbook-wide limits and pre-cancellation roll back', async () => {
  const bytes = await orderReport().xlsx.writeBuffer();
  const dest = report(Workbook);
  const old = dest.getWorksheet();
  for (const limit of [
    'maxEntries',
    'maxInputBytes',
    'maxSharedStrings',
    'maxStyles',
    'maxCells',
    'maxRelationships',
    'maxRows',
    'maxColumns',
  ]) {
    await assert.rejects(dest.xlsx.load(bytes, { limits: { [limit]: 1 } }), {
      code: 'LIMIT',
      limit,
    });
  }
  await assert.rejects(dest.xlsx.load(bytes, { signal: AbortSignal.abort() }), { code: 'ABORTED' });
  await assert.rejects(dest.xlsx.load(bytes, { limits: { maxCells: 0 } }), RangeError);
  assert.equal(dest.getWorksheet(), old);
});

test('sparse coordinates stay sparse and literal escape sequences survive', async () => {
  const original = new Workbook();
  original.addWorksheet('_x005F_').getCell('XFD1048576').value = '\u0001_x0041_';
  const sheet = (
    await new Workbook().xlsx.load(await original.xlsx.writeBuffer(), {
      limits: { maxRows: 1, maxCells: 1 },
    })
  ).getWorksheet();
  assert.equal(sheet.name, '_x005F_');
  assert.equal(sheet.findRow(1), undefined);
  assert.equal(sheet.getCell('XFD1048576').value, '\u0001_x0041_');
});

test('Node read and write interoperate with byte streams, source errors leave state intact', async () => {
  const { Readable, Writable } = await import('node:stream');
  const data = [];
  const dest = new Writable({
    write(chunk, _encoding, done) {
      data.push(chunk);
      done();
    },
  });
  const book = report(Workbook);
  await book.xlsx.write(dest);
  assert.ok(dest.writableFinished);
  const again = await new Workbook().xlsx.read(Readable.from(data));
  assert.deepEqual(snapshot(again), snapshot(book));
  const old = again.getWorksheet();
  await assert.rejects(
    again.xlsx.read(
      Readable.from(
        (async function* () {
          yield data[0];
          throw new Error('source error');
        })(),
      ),
    ),
    /source error/,
  );
  assert.equal(again.getWorksheet(), old);
});

test('formula without cache and dates next to Excel leap-day boundary', async () => {
  for (const date1904 of [true, false]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    book
      .addWorksheet()
      .addRow([
        { formula: '1+1' },
        new Date('1900-02-28T23:59:59.999Z'),
        new Date('1900-03-01T00:00:00Z'),
        new Date('2024-02-29T12:34:56Z'),
      ]);
    const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    assert.deepEqual(snapshot(loaded), snapshot(book));
  }
});

test('aggregate sheet and merge budgets honor the exact boundary', async () => {
  const book = new Workbook();
  for (let i = 0; i < 2; i++) book.addWorksheet().mergeCells('A1:B2');
  const data = await book.xlsx.writeBuffer();
  assert.equal(
    (await new Workbook().xlsx.load(data, { limits: { maxWorksheets: 2, maxMerges: 2 } }))
      .worksheets.length,
    2,
  );
  for (const key of ['maxWorksheets', 'maxMerges']) {
    await assert.rejects(new Workbook().xlsx.load(data, { limits: { [key]: 1 } }), {
      code: 'LIMIT',
      limit: key,
    });
  }
});

test('a missing workbook or CSV file is reported by its path', async () => {
  const path = join(tmpdir(), 'excelts-missing', 'report.xlsx');
  const book = new Workbook();
  book.addWorksheet('Kept');
  for (const format of [book.xlsx, book.csv, new ModelContainer(book.model).xlsx])
    await assert.rejects(format.readFile(path), (error) => {
      assert.equal(error.message, 'File not found: ' + path);
      assert.equal(error.code, 'ENOENT');
      assert.equal(error.errno, error.cause.errno);
      assert.ok(error.errno < 0);
      assert.equal(error.path, path);
      return true;
    });
  // Any other failure keeps the message of the file system.
  await assert.rejects(book.xlsx.readFile(tmpdir()), { code: 'EISDIR', message: /^EISDIR/ });
  assert.deepEqual(
    book.worksheets.map((sheet) => sheet.name),
    ['Kept'],
  );
  // As in ExcelJS, so does a missing picture.
  book.addImage({ filename: path, extension: 'png' });
  book.worksheets[0].addImage(0, 'A1:B2');
  await assert.rejects(book.xlsx.writeBuffer(), { code: 'ENOENT', message: /^ENOENT/ });
});
