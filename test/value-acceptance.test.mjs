import assert from 'node:assert/strict';
import test from 'node:test';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

async function sheetXml(book, streaming, part = 'xl/worksheets/sheet1.xml') {
  if (streaming) await book.commit();
  const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
  return { bytes, xml: strFromU8(unzipSync(bytes)[part]) };
}
const writer = (streaming) =>
  streaming ? new stream.xlsx.WorkbookWriter({ useStyles: true }) : new Workbook();

test('merging occupied cells keeps the master value and style, or follower styles', async () => {
  for (const streaming of [false, true]) {
    const book = writer(streaming);
    const sheet = book.addWorksheet('M');
    sheet.getCell('A1').value = 'master';
    sheet.getCell('A1').font = { bold: true };
    sheet.getCell('B2').value = 'gone';
    sheet.getCell('B2').numFmt = '0.00';
    sheet.getCell('D1').value = 'kept';
    sheet.getCell('E1').value = 'gone';
    sheet.getCell('E1').font = { italic: true };
    sheet.mergeCells('A1:B2');
    sheet.mergeCellsWithoutStyle('D1:E1');
    assert.equal(sheet.getCell('B2').value, 'master');
    assert.equal(sheet.getCell('B2').style, sheet.getCell('A1').style);
    assert.equal(sheet.getCell('E1').value, 'kept');
    assert.deepEqual(sheet.getCell('E1').font, { italic: true });
    const { bytes } = await sheetXml(book, streaming);
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.equal(copy.getCell('B2').value, 'master');
    assert.equal(copy.getCell('B2').font.bold, true);
    assert.equal(copy.getCell('E1').font.italic, true);
    copy.unMergeCells('A1');
    assert.equal(copy.getCell('B2').value, null);
  }
});

test('follower values are discarded from models', () => {
  const book = new Workbook(),
    sheet = book.addWorksheet();
  sheet.addRow(['a', 'b']);
  const model = sheet.model;
  model.merges = ['A1:B1'];
  sheet.model = model;
  assert.equal(sheet.getCell('B1').value, 'a');
  sheet.unMergeCells('A1');
  assert.equal(sheet.getCell('B1').value, null);
});

test('a row insert keeps a merge over values', () => {
  const sheet = new Workbook().addWorksheet();
  sheet.addRow([1, 2]);
  sheet.addRow([3, 4]);
  sheet.mergeCells('A1:B2');
  sheet.insertRow(1, ['Inserted']);
  for (const address of ['B2', 'A3', 'B3'])
    assert.equal(sheet.getCell(address).master, sheet.getCell('A2'));
  assert.equal(sheet.getCell('B3').value, 1);
});

test('sheet names use the ExcelJS messages and truncation', (t) => {
  const warn = t.mock.method(console, 'warn', () => {});
  const book = new Workbook();
  const long = 'ThisIsAWorksheetNameThatIsLongerThan31';
  const sheet = book.addWorksheet(long);
  assert.equal(sheet.name, long.slice(0, 31));
  assert.equal(
    warn.mock.calls[0].arguments[0],
    `Worksheet name ${long} exceeds 31 chars. This will be truncated`,
  );
  // A truncated surrogate pair or trailing quote would not be a storable name.
  assert.equal(book.addWorksheet('a'.repeat(30) + '😀').name, 'a'.repeat(30));
  assert.throws(() => book.addWorksheet('b'.repeat(30) + "'b"), /single quotation mark/);
  assert.equal(book.addWorksheet('history').name, 'history');
  for (const [name, message] of [
    ['', "The name can't be empty."],
    [5, 'The name has to be a string.'],
    ['History', 'The name "History" is protected. Please use a different name.'],
    ['a*b', 'Worksheet name a*b cannot include any of the following characters: * ? : \\ / [ ]'],
    ["'a", "The first or last character of worksheet name cannot be a single quotation mark: 'a"],
    [long.toUpperCase(), `Worksheet name already exists: ${long.toUpperCase().slice(0, 31)}`],
  ])
    assert.throws(() => book.addWorksheet(name), { message });
});

test('any XML-safe hyperlink target survives both writers', async () => {
  const targets = [
    'www.example.com?a=1&b=2',
    '../docs/a b.pdf',
    'file:///tmp/a',
    'ftp://example.org/x',
    '\\\\server\\share\\a.xlsx',
    'javascript:alert("<x>")',
    'a\tb\nc\rd',
  ];
  for (const streaming of [false, true]) {
    const book = writer(streaming);
    const sheet = book.addWorksheet('L');
    for (const hyperlink of targets) sheet.addRow([{ text: 't', hyperlink }]).commit?.();
    const { bytes } = await sheetXml(book, streaming);
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(
      targets.map((_, i) => copy.getCell(i + 1, 1).hyperlink),
      targets,
    );
  }
});

test('a range without a share type declares where followers go', async () => {
  for (const streaming of [false, true]) {
    const book = writer(streaming);
    const sheet = book.addWorksheet('F');
    sheet.getCell('A1').value = { formula: 'ROW()+COLUMN()', ref: 'A1:B2', result: 2 };
    sheet.getCell('B1').value = { sharedFormula: 'A1', result: 3 };
    sheet.getCell('A2').value = { sharedFormula: 'A1', result: 3 };
    sheet.getCell('B2').value = { sharedFormula: 'A1', result: 4 };
    const { bytes, xml } = await sheetXml(book, streaming);
    assert.match(xml, /<f t="shared" ref="A1:B2" si="0">/);
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(copy.getCell('A1').value, {
      formula: 'ROW()+COLUMN()',
      shareType: 'shared',
      ref: 'A1:B2',
      result: 2,
    });
    assert.equal(copy.getCell('B2').formula, 'ROW()+COLUMN()');
  }
  const book = new Workbook();
  book.addWorksheet().getCell('A1').value = { formula: '1', ref: 'A1:A2' };
  assert.match((await sheetXml(book, false)).xml, /<f>1<\/f>/);
});

test('a streaming row can share a formula with followers of the same row', async () => {
  const book = writer(true);
  const sheet = book.addWorksheet('F');
  sheet.addRow([1, { formula: 'A1+1' }, { sharedFormula: 'B1' }, { sharedFormula: 'B1' }]);
  const { bytes, xml } = await sheetXml(book, true);
  assert.match(xml, /<f t="shared" ref="B1:D1" si="0">A1\+1<\/f>/);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.getCell('D1').formula, 'C1+1');
  const later = writer(true);
  const tab = later.addWorksheet('F');
  tab.getCell('A1').value = { formula: '1' };
  tab.getCell('A1').model;
  tab.getRow(1).commit();
  tab.getCell('A2').value = { sharedFormula: 'A1' };
  assert.throws(() => tab.getRow(2).commit(), /shared formula/i);
});

async function loadSheet(rows, extra = '', options) {
  const source = new Workbook();
  source.addWorksheet('Data');
  const files = unzipSync(await source.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(files[path]);
  const changed = xml.replace(/<sheetData[\s\S]*?(\/>|<\/sheetData>)/, () => {
    return `<sheetData>${rows}</sheetData>${extra}`;
  });
  assert.notEqual(changed, xml);
  files[path] = strToU8(changed);
  return (await new Workbook().xlsx.load(zipSync(files), options)).getWorksheet();
}

test('unstyled blank cells are counted but not created', async () => {
  const rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="0"/><c r="AMJ1"/></row>';
  const sheet = await loadSheet(rows, '', { limits: { maxCells: 3 } });
  assert.equal(sheet.columnCount, 1);
  assert.equal(sheet.findCell('B1'), undefined);
  assert.equal(sheet.findCell('AMJ1'), undefined);
  await assert.rejects(loadSheet(rows, '', { limits: { maxCells: 2 } }), { limit: 'maxCells' });
  await assert.rejects(loadSheet('<row r="1"><c r="B1"/><c r="A2"/></row>'));
  const linked = await loadSheet(
    '<row r="1"><c r="B1"/></row>',
    '<hyperlinks><hyperlink ref="B1" location="Data!A1"/><hyperlink ref="C1" location="Data!A1"/></hyperlinks>',
  );
  assert.equal(linked.getCell('B1').hyperlink, '#Data!A1');
  assert.equal(linked.findCell('C1'), undefined);
});

test('an inline string cell without its string element is blank', async () => {
  const sheet = await loadSheet(
    '<row r="1"><c r="A1" t="inlineStr"></c><c r="B1" t="inlineStr"><is><t></t></is></c>' +
      '<c r="C1" s="0" t="inlineStr"><f>A1</f></c></row>',
  );
  assert.equal(sheet.getCell('A1').value, null);
  assert.equal(sheet.getCell('B1').value, '');
  assert.deepEqual(sheet.getCell('C1').value, { formula: 'A1' });
});

test('a one-cell array range keeps its short spelling', async () => {
  for (const ref of ['A1', 'A1:A1']) {
    const expected = { formula: '1+1', shareType: 'array', ref: 'A1', result: 2 };
    const loaded = await loadSheet(
      `<row r="1"><c r="A1"><f t="array" ref="${ref}">1+1</f><v>2</v></c></row>`,
    );
    assert.deepEqual(loaded.getCell('A1').value, expected);
    for (const streaming of [false, true]) {
      const book = writer(streaming);
      const sheet = book.addWorksheet('M');
      sheet.getCell('A1').value = { ...expected, ref };
      sheet.fillFormula('B1', '2', [2], 'array');
      assert.deepEqual(sheet.getCell('A1').value, expected);
      assert.equal(sheet.getCell('A1').model.ref, 'A1');
      assert.equal(sheet.getCell('B1').value.ref, 'B1');
      const { xml } = await sheetXml(book, streaming);
      assert.match(xml, /<f t="array" ref="A1">/);
      assert.match(xml, /<f t="array" ref="B1">/);
    }
  }
});

test('error codes outside the known list load, copy and write back unchanged', async () => {
  const codes = ['#PYTHON!', '#BUSY!', '#_x0041_', '#a&<b>\r'];
  for (const streaming of [false, true]) {
    const book = writer(streaming);
    const sheet = book.addWorksheet('E');
    for (const error of codes) sheet.addRow([{ error }, { formula: 'NA()', result: { error } }]);
    const { bytes, xml } = await sheetXml(book, streaming);
    assert.match(xml, /<v>#_x0041_<\/v>/);
    assert.match(xml, /<v>#a&amp;&lt;b&gt;&#13;<\/v>/);
    const copy = await new Workbook().xlsx.load(bytes);
    const restored = new Workbook();
    restored.model = copy.model;
    for (const [i, error] of codes.entries()) {
      assert.deepEqual(restored.getWorksheet().getCell(i + 1, 1).value, { error });
      assert.deepEqual(restored.getWorksheet().getCell(i + 1, 2).result, { error });
    }
    const read = [];
    for await (const item of new stream.xlsx.WorkbookReader(Readable.from([bytes])))
      for await (const row of item) read.push([row.getCell(1).value, row.getCell(2).result]);
    assert.deepEqual(
      read,
      codes.map((error) => [{ error }, { error }]),
    );
  }
});

test('error text without a leading hash or with unsafe characters is refused, or text on import', async () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  for (const error of ['', 'foo', ' #N/A', '#\u0000', '#\ud800', '#' + 'a'.repeat(32767), 5])
    assert.throws(() => (cell.value = { error }), /Unknown Excel error/);
  const book = new Workbook();
  book.addWorksheet().getCell('A1').value = { error: '#N/A' };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  parts[path] = strToU8(strFromU8(parts[path]).replace('#N/A', 'foo'));
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(copy.getWorksheet().getCell('A1').value, 'foo');
});
