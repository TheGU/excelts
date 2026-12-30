import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, Anchor, stream } from '@thegu/excelts';
import { strFromU8, unzipSync } from 'fflate';

test('column lookup, stable identity, key precedence, and width mutation', () => {
  const sheet = new Workbook().addWorksheet('Sheet');
  sheet.columns = [
    { key: 'name', width: 12 },
    { key: 'A', header: 'Title' },
  ];
  const first = sheet.getColumn(1);
  assert.equal(sheet.getColumn('name'), first);
  assert.equal(first.letter, 'A');
  assert.equal(sheet.getColumn('A').number, 2);
  first.width = 22;
  assert.equal(sheet.columns[0].width, 22);
  assert.equal(sheet.getColumn('name').width, 22);
  assert.throws(() => {
    first.width = 300;
  }, RangeError);
  assert.equal(first.width, 22);
});

test('width edits leave changed headers untouched and reset independently', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.columns = [{ header: 'Initial', key: 'title', width: 10 }];
  sheet.getCell('A1').value = 'Edited';
  const column = sheet.getColumn('title');
  column.width = 25;
  assert.equal(sheet.getCell('A1').value, 'Edited');
  assert.equal(sheet.getColumn('A'), column);
  assert.equal(column.header, 'Initial');
  assert.equal(column.key, 'title');
  column.width = undefined;
  assert.equal(sheet.getColumn(1).width, undefined);
  assert.throws(() => sheet.getColumn('notFound'), RangeError);
  assert.throws(() => sheet.getColumn(16385), RangeError);
  assert.equal(sheet.getColumn('D').number, 4);
  assert.equal(sheet.getColumn(4).width, undefined);
});

test('a zero width is kept through saves and leaves anchors finite', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const column = sheet.getColumn(2);
  column.width = 0;
  assert.equal(column.width, 0);
  assert.equal(column.isCustomWidth, true);
  for (const bad of [-1, NaN, Infinity, 256]) assert.throws(() => (column.width = bad), RangeError);
  const anchor = new Anchor(sheet, { col: 1.5, row: 0 });
  assert.deepEqual([anchor.nativeCol, anchor.nativeColOff, anchor.col], [1, 0, 1]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getColumn(2).width, 0);
  const modelCopy = new Workbook();
  modelCopy.model = copy.model;
  assert.equal(modelCopy.getWorksheet().getColumn(2).width, 0);
});

test('a definition without a width leaves the default width of the sheet alone', async () => {
  const path = 'xl/worksheets/sheet1.xml';
  const xml = (bytes) => strFromU8(unzipSync(bytes)[path]);
  const cols = (bytes) =>
    Array.from(xml(bytes).matchAll(/<col [^>]*>/g), ([tag]) =>
      Object.fromEntries(
        Array.from(tag.matchAll(/(\w+)="([^"]*)"/g), ([, key, value]) => [key, value]),
      ),
    );
  const saved = async (edit, properties = { defaultColWidth: 20 }) => {
    const book = new Workbook();
    edit(book.addWorksheet('S', { properties }), book);
    const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
    const sheet = writer.addWorksheet('S', { properties });
    edit(sheet, writer);
    sheet.getCell('E3').value = 1;
    await writer.commit();
    const [document, streamed] = [await book.xlsx.writeBuffer(), writer.stream.read()];
    assert.match(xml(document), /<sheetFormatPr[^>]* defaultColWidth="20"/);
    assert.deepEqual(cols(streamed), cols(document));
    return { book, bytes: document, cols: cols(document) };
  };
  const define = (sheet) =>
    (sheet.columns = [
      { header: 'Id', key: 'id' },
      { width: 12 },
      { header: ['A', 'B'] },
      { width: 7 },
    ]);
  const written = [
    { min: '2', max: '2', width: '12', customWidth: '1' },
    { min: '4', max: '4', width: '7', customWidth: '1' },
  ];
  const plain = await saved(define);
  assert.deepEqual(plain.cols, written);
  // The width still reads as in ExcelJS.
  assert.equal(plain.book.getWorksheet().getColumn('id').width, 9);
  const copies = {
    model: async () => {
      const copy = new Workbook();
      copy.model = plain.book.model;
      return cols(await copy.xlsx.writeBuffer());
    },
    file: async () => cols(await (await new Workbook().xlsx.load(plain.bytes)).xlsx.writeBuffer()),
    columns: async () =>
      (await saved((sheet) => (sheet.columns = define(new Workbook().addWorksheet())))).cols,
    definition: async () =>
      (
        await saved((sheet) => {
          define(sheet);
          sheet.getColumn(4).width = 30;
          sheet.getColumn(1).defn = { header: 'Id' };
          sheet.getColumn(4).defn = { width: 7 };
        })
      ).cols,
  };
  for (const [name, copy] of Object.entries(copies)) assert.deepEqual(await copy(), written, name);
  const moved = await saved((sheet) => {
    define(sheet);
    if (!(sheet.workbook instanceof stream.xlsx.WorkbookWriter))
      return sheet.spliceColumns(1, 0, []);
    sheet.columns = [{}, ...sheet.columns];
  });
  assert.deepEqual(
    moved.cols.map(({ min, width }) => [min, width]),
    [
      ['3', '12'],
      ['5', '7'],
    ],
  );

  // Another setting needs the record. openpyxl and LibreOffice read one without
  // a width at their own default, so it repeats the default of the sheet.
  const format = (sheet) => {
    sheet.columns = [
      { header: 'A', style: { numFmt: '0.00' } },
      { header: 'B' },
      { header: 'C', hidden: true },
      { header: 'D', outlineLevel: 1 },
      { header: 'E', hidden: true, width: 9 },
    ];
    sheet.getColumn(6).font = { bold: true };
  };
  const formatted = await saved(format);
  const records = [
    { min: '1', max: '1', width: '20', style: '1' },
    { min: '3', max: '3', hidden: '1', width: '20' },
    { min: '4', max: '4', outlineLevel: '1', collapsed: '1', width: '20' },
    { min: '5', max: '5', hidden: '1', width: '9', customWidth: '1' },
    { min: '6', max: '6', width: '20', style: '2' },
  ];
  assert.deepEqual(formatted.cols, records);
  assert.equal(formatted.book.getWorksheet().getColumn(1).width, 9);
  const copied = new Workbook();
  copied.model = formatted.book.model;
  assert.deepEqual(cols(await copied.xlsx.writeBuffer()), records);
  // Without a default on the sheet the width that ExcelJS writes stays.
  const bare = new Workbook();
  format(bare.addWorksheet());
  assert.deepEqual(
    cols(await bare.xlsx.writeBuffer()).map(({ width, customWidth }) => [width, customWidth]),
    records.map(() => ['9', '1']),
  );
  // A width of 9 that somebody chose differs from the default and is kept.
  const nine = [{ min: '1', max: '1', width: '9', customWidth: '1' }];
  for (const edit of [
    (sheet) => (sheet.columns = [{ header: 'A', width: 9 }]),
    (sheet) => {
      sheet.columns = [{ header: 'A' }];
      sheet.getColumn(1).width = 9;
    },
  ]) {
    const chosen = await saved(edit);
    assert.deepEqual(chosen.cols, nine);
    const again = await new Workbook().xlsx.load(chosen.bytes);
    assert.deepEqual(cols(await again.xlsx.writeBuffer()), nine);
  }
});
