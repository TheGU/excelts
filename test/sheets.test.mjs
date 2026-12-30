import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

test('sheet order, removal, ID reuse and lookup follow ExcelJS', () => {
  const book = new Workbook();
  const a = book.addWorksheet();
  const b = book.addWorksheet('Notes');
  const c = book.addWorksheet();
  assert.deepEqual([a.name, b.name, c.name], ['sheet1', 'Notes', 'sheet3']);
  assert.equal(book.getWorksheet(2), b);
  assert.throws(() => book.addWorksheet('notes'), /already exists/);
  assert.equal(book.removeWorksheet('Notes'), undefined);
  assert.deepEqual(book.worksheets, [a, c]);
  const seen = [];
  book.eachSheet((sheet) => seen.push(sheet));
  assert.deepEqual(seen, [a, c]);
  const d = book.addWorksheet();
  assert.equal(d.id, 2);
  assert.equal(d.name, 'sheet2');
  assert.deepEqual(book.worksheets, [a, c, d]);
  assert.equal(book.getWorksheet(3), c);
  assert.equal(book.removeWorksheet(999), undefined);
});

test('getWorksheet() picks the lowest ID while iteration follows tab order', () => {
  const book = new Workbook();
  const first = book.addWorksheet('First');
  const second = book.addWorksheet('Second');
  const third = book.addWorksheet('Third');
  book.removeWorksheet(first.id);
  assert.equal(book.getWorksheet(), second);
  const fourth = book.addWorksheet('Fourth');
  assert.equal(book.getWorksheet(), fourth);
  const visits = [];
  book.eachSheet((sheet, id) => visits.push([sheet.name, id]));
  assert.deepEqual(visits, [
    [second.name, 2],
    [third.name, 3],
    [fourth.name, 1],
  ]);
  book.removeWorksheet('Fourth');
  book.removeWorksheet(2);
  book.removeWorksheet(3);
  assert.equal(book.getWorksheet(), undefined);
});

test('worksheet creation validates legacy tab colors and retains supplied records', async () => {
  const book = new Workbook();
  const color = { theme: 4, tint: 0.25 };
  book.addWorksheet('Red', 'FFFF0000');
  book.addWorksheet('Blue', { argb: '0000ff' });
  book.addWorksheet('Theme', color);
  book.addWorksheet('Indexed', { indexed: 5 });
  color.theme = 2;
  const expected = [
    { argb: 'FFFF0000' },
    { argb: 'FF0000FF' },
    { theme: 2, tint: 0.25 },
    { indexed: 5 },
  ];
  assert.deepEqual(
    book.worksheets.map((s) => s.properties.tabColor),
    [expected[0], { argb: '0000ff' }, color, expected[3]],
  );
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    loaded.worksheets.map((s) => s.properties.tabColor),
    expected,
  );
  for (const invalid of ['xyz', { argb: 'FFFF0000', indexed: 3 }, { theme: 20 }])
    assert.throws(() => book.addWorksheet('Bad', invalid), RangeError);
  assert.equal(book.nextId, 5);
});

test('initial filters use the same validation and editable endpoints as worksheet assignments', async () => {
  const book = new Workbook();
  const autoFilter = { from: 'B2', to: { row: 4, column: 6 } };
  const sheet = book.addWorksheet('Filtered', { autoFilter, state: 'hidden' });
  book.addWorksheet('Other', { autoFilter: 'A1:C2' });
  assert.deepEqual(sheet.autoFilter, autoFilter);
  sheet.autoFilter.to.row = 6;
  assert.throws(() => book.addWorksheet('Bad', { autoFilter: 'XFE5:A1' }), RangeError);
  assert.equal(book.nextId, 3);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet('Filtered').autoFilter, 'B2:F6');
  assert.equal(copy.getWorksheet('Filtered').state, 'hidden');
  assert.equal(copy.getWorksheet('Other').autoFilter, 'A1:C2');
});

test('filter corners normalize on capture while caller-owned endpoints stay editable', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Filtered', { autoFilter: 'Z5:A1' });
  assert.equal(sheet.autoFilter, 'A1:Z5');
  const endpoints = { from: { row: 3, column: 4 }, to: '$B$6' };
  sheet.autoFilter = endpoints;
  endpoints.from.column = 8;
  assert.equal(sheet.autoFilter, endpoints);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().autoFilter, 'B3:H6');
  assert.equal(sheet.autoFilter, endpoints);
  for (const ref of ['Data!A1:C4', 'B2:A0', 'A2:XFE1', 'C3:B2:A1', 'B:A']) {
    assert.throws(() => {
      sheet.autoFilter = ref;
    }, RangeError);
    assert.equal(sheet.autoFilter, endpoints);
  }
  endpoints.from.row = 0;
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  assert.equal(book.getWorksheet(), sheet);
});

test('editable tab positions preserve ID lookup and use ID order to break ties', async () => {
  const book = new Workbook();
  const a = book.addWorksheet('A');
  book.addWorksheet('B');
  const c = book.addWorksheet('C');
  book.removeWorksheet('B');
  const d = book.addWorksheet('D');
  const order = () => book.worksheets.map((s) => [s.id, s.orderNo]);
  assert.deepEqual(order(), [
    [1, 1],
    [3, 3],
    [2, 4],
  ]);
  c.orderNo = -1;
  d.orderNo = 0.5;
  assert.deepEqual(order(), [
    [3, -1],
    [2, 0.5],
    [1, 1],
  ]);
  assert.equal(book.getWorksheet(), a);
  assert.equal(book.getWorksheet(2), d);
  assert.equal(book.getWorksheet('C'), c);
  const visits = [];
  book.eachSheet((s, id) => visits.push([s.name, id]));
  assert.deepEqual(visits, [
    ['C', 3],
    ['D', 2],
    ['A', 1],
  ]);
  a.orderNo = c.orderNo = d.orderNo = 7;
  assert.deepEqual(order(), [
    [1, 7],
    [2, 7],
    [3, 7],
  ]);
  const csv = await book.csv.read(
    (async function* () {
      yield 'value';
    })(),
    { sheetName: 'CSV' },
  );
  assert.equal(csv.orderNo, 8);
  book.removeWorksheet(csv.id);
  assert.equal(book.addWorksheet('Last').orderNo, 8);
});

test('tab order survives export with its sheet-scoped print settings and names', async () => {
  const book = new Workbook();
  book.addWorksheet('First').addRow(['one']);
  const second = book.addWorksheet('Second');
  second.addRow(['two']);
  second.getCell('A1').name = 'Amount';
  second.pageSetup = { printArea: 'A1:C8', printTitlesRow: '1:2' };
  second.orderNo = 0;
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy.worksheets.map((s) => [s.id, s.orderNo, s.getCell('A1').value]),
    [
      [2, 0, 'two'],
      [1, 1, 'one'],
    ],
  );
  assert.equal(copy.getWorksheet().pageSetup.printArea, undefined);
  assert.equal(copy.getWorksheet(2).pageSetup.printArea, 'A1:C8');
  assert.equal(copy.getWorksheet(2).pageSetup.printTitlesRow, '1:2');
  assert.equal(copy.getWorksheet(2).getCell('A1').name, 'Amount');
  assert.equal(copy.addWorksheet().orderNo, 2);
});

test('invalid worksheet order writes leave tab order unchanged', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('One');
  book.addWorksheet('Two');
  for (const value of ['3', undefined, NaN, Infinity, -Infinity, null, Number.MAX_VALUE]) {
    assert.throws(() => {
      sheet.orderNo = value;
    }, RangeError);
    assert.equal(sheet.orderNo, 1);
  }
});

test('worksheet property copies retain whole records, nested settings and styled colors', () => {
  for (const reverse of [false, true]) {
    const source = new Workbook();
    const color = { argb: '102030' };
    const outlineProperties = { summaryBelow: false, summaryRight: true };
    const options = { properties: { tabColor: color, outlineProperties } };
    const one = source.addWorksheet('One');
    const two = source.addWorksheet('Two');
    const three = source.addWorksheet('Three', options);
    const equal = source.addWorksheet('Equal', structuredClone(options));
    one.properties = two.properties = { ...one.properties, ...options.properties };
    const styled = source.addWorksheet('Styled');
    styled.orderNo = reverse ? -1 : 10;
    styled.getCell('A1').value = 1;
    styled.getCell('A1').font = { bold: true, color };
    const snapshot = source.model;
    const tab = (name) => snapshot.worksheets.find((s) => s.name === name);
    const props = tab('One').properties;
    assert.equal(props, tab('Two').properties);
    assert.notEqual(props, tab('Three').properties);
    assert.equal(props.tabColor, tab('Three').properties.tabColor);
    assert.equal(props.outlineProperties, tab('Three').properties.outlineProperties);
    assert.equal(props.tabColor, tab('Styled').rows[0].cells[0].style.font.color);
    assert.notEqual(props.tabColor, tab('Equal').properties.tabColor);
    assert.notEqual(props.outlineProperties, tab('Equal').properties.outlineProperties);
    assert.equal(props.tabColor.argb, 'FF102030');
    const copy = new Workbook();
    copy.model = snapshot;
    const a = copy.getWorksheet('One'),
      b = copy.getWorksheet('Two'),
      c = copy.getWorksheet('Three');
    assert.equal(a.properties, b.properties);
    assert.notEqual(a.properties, c.properties);
    a.properties.defaultRowHeight = 28;
    b.properties.outlineProperties.summaryRight = false;
    c.properties.tabColor.argb = 'FF778899';
    assert.equal(b.properties.defaultRowHeight, 28);
    assert.equal(c.properties.outlineProperties.summaryRight, false);
    assert.equal(copy.getWorksheet('Styled').getCell('A1').font.color.argb, 'FF778899');
    assert.equal(copy.getWorksheet('Equal').properties.tabColor.argb, 'FF102030');
    assert.equal(copy.getWorksheet('Equal').properties.outlineProperties.summaryRight, true);
    assert.equal(props.defaultRowHeight, 15);
    assert.equal(props.outlineProperties.summaryRight, true);
    assert.equal(props.tabColor.argb, 'FF102030');
    assert.equal(one.properties.defaultRowHeight, 15);
    assert.equal(three.properties.outlineProperties.summaryRight, true);
    assert.equal(color.argb, '102030');
    assert.equal(equal.properties.tabColor.argb, '102030');
  }
});

test('a standalone sheet can share a tab color with a font, a fill and a conditional style', async () => {
  const sheet = new Workbook().addWorksheet();
  const color = { argb: 'FF123456' };
  sheet.properties.tabColor = color;
  const cell = sheet.getCell('A1');
  cell.value = 1;
  cell.font = { color };
  cell.fill = { type: 'pattern', pattern: 'solid', fgColor: color };
  sheet.addConditionalFormatting({
    ref: 'B1',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: { color } } }],
  });
  const model = sheet.model;
  sheet.model = model;
  const result = sheet.getCell('A1');
  assert.equal(result.font.color, sheet.properties.tabColor);
  assert.equal(result.fill.fgColor, sheet.properties.tabColor);
  assert.equal(
    sheet.conditionalFormattings[0].rules[0].style.font.color,
    sheet.properties.tabColor,
  );
  result.font.color.argb = 'FF998877';
  assert.equal(sheet.properties.tabColor.argb, 'FF998877');
  assert.equal(color.argb, 'FF123456');
  assert.equal(model.properties.tabColor.argb, 'FF123456');
  const loaded = await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer());
  const saved = loaded.getWorksheet();
  assert.equal(saved.properties.tabColor.argb, 'FF998877');
  assert.equal(saved.getCell('A1').font.color.argb, 'FF998877');
  assert.notEqual(saved.properties.tabColor, saved.getCell('A1').font.color);
});

test('a workbook transfer validates each shared property getter once and rejects later edits', () => {
  const book = new Workbook();
  const one = book.addWorksheet('One'),
    two = book.addWorksheet('Two'),
    three = book.addWorksheet('Three');
  const reads = [];
  const color = {
    get argb() {
      reads.push('color');
      return 'abcdef';
    },
  };
  const outlineProperties = {
    get summaryBelow() {
      reads.push('outline');
      return false;
    },
  };
  one.properties = two.properties = {
    ...one.properties,
    tabColor: color,
    outlineProperties,
    get defaultRowHeight() {
      reads.push('height');
      return 18;
    },
  };
  three.properties.tabColor = color;
  three.properties.outlineProperties = outlineProperties;
  three.getCell('A1').font = { color };
  for (let pass = 0; pass < 2; pass++) {
    reads.length = 0;
    const model = book.model;
    assert.deepEqual(reads.sort(), ['color', 'height', 'outline']);
    const props = model.worksheets[1].properties;
    assert.equal(props.tabColor.argb, 'FFABCDEF');
    assert.equal(props.outlineProperties.summaryRight, true);
    if (pass) props.tabColor.argb = 'bad';
    else props.outlineProperties.summaryBelow = 10;
    assert.throws(() => (book.model = model));
    assert.equal(book.getWorksheet('One'), one);
    assert.equal(one.properties, two.properties);
    assert.equal(three.getCell('A1').font.color, color);
  }
});

test('properties shallow-copy options, keep live nested edits and detach model snapshots', async () => {
  const book = new Workbook();
  const input = {
    defaultRowHeight: 18,
    tabColor: { argb: 'FF0000FF' },
    outlineProperties: { summaryBelow: true, summaryRight: true },
  };
  const sheet = book.addWorksheet('Report', { properties: input });
  input.defaultRowHeight = 20;
  assert.equal(sheet.properties.defaultRowHeight, 18);
  assert.equal(sheet.properties.tabColor, input.tabColor);
  assert.equal(sheet.properties.outlineProperties, input.outlineProperties);
  input.tabColor.argb = '123abc';
  input.outlineProperties.summaryRight = false;
  const saved = book.model;
  assert.equal(saved.worksheets[0].properties.tabColor.argb, 'FF123ABC');
  input.tabColor.argb = 'bad';
  assert.throws(() => book.model, RangeError);
  await assert.rejects(book.xlsx.writeBuffer(), RangeError);
  const copy = new Workbook();
  copy.model = saved;
  saved.worksheets[0].properties.tabColor.argb = 'FFEEEEEE';
  assert.equal(copy.getWorksheet().properties.tabColor.argb, 'FF123ABC');
  assert.equal(copy.getWorksheet().properties.outlineProperties.summaryRight, false);
});

test('direct properties assignment stays live and imported tab colors remain editable', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Report');
  const settings = { ...sheet.properties, tabColor: { argb: 'FF0000FF' } };
  sheet.properties = settings;
  assert.equal(sheet.properties, settings);
  settings.defaultRowHeight = 26;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const imported = loaded.getWorksheet();
  assert.equal(imported.properties.defaultRowHeight, 26);
  imported.properties.tabColor.argb = 'FF123456';
  const again = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.equal(again.getWorksheet().properties.tabColor.argb, 'FF123456');
});

test('undefined restores the ID-based name across tab moves, ID reuse and reload', async () => {
  const book = new Workbook();
  book.addWorksheet('First');
  const removed = book.addWorksheet('Temporary');
  book.addWorksheet('Third');
  book.removeWorksheet(removed.id);
  const original = book.addWorksheet('Details');
  original.orderNo = 0;
  original.getCell('A1').value = 42;
  original.getCell('A1').name = 'Amount';
  original.pageSetup = { printArea: 'A1:B3' };
  const imported = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const source of [book, imported]) {
    const sheet = source.getWorksheet('Details');
    assert.equal(sheet.id, 2);
    assert.equal(source.worksheets[0], sheet);
    sheet.name = undefined;
    sheet.name = undefined;
    assert.equal(sheet.name, 'sheet2');
    assert.equal(source.getWorksheet('sheet2'), sheet);
    assert.equal(source.getWorksheet('Details'), undefined);
    assert.deepEqual(source.definedNames.getRanges('Amount').ranges, ['sheet2!$A$1']);
    const saved = await new Workbook().xlsx.load(await source.xlsx.writeBuffer());
    const loaded = saved.getWorksheet('sheet2');
    assert.equal(loaded.getCell('A1').value, 42);
    assert.equal(loaded.getCell('A1').name, 'Amount');
    assert.equal(loaded.pageSetup.printArea, 'A1:B3');
    assert.equal(saved.worksheets[0], loaded);
  }
});

test('worksheet name reset and case-only collisions are atomic and recoverable', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Details');
  const conflict = book.addWorksheet('Sheet1');
  sheet.name = 'Details';
  for (const value of [undefined, 'DETAILS', 'sheet1']) {
    assert.throws(() => {
      sheet.name = value;
    }, /Worksheet name already exists/);
    assert.equal(book.getWorksheet('Details'), sheet);
    assert.equal(book.getWorksheet('Sheet1'), conflict);
  }
  for (const value of [null, 123, '', 'History', 'a/b', "'bad"]) {
    assert.throws(() => {
      sheet.name = value;
    }, RangeError);
    assert.equal(sheet.name, 'Details');
  }
  book.removeWorksheet(conflict.id);
  sheet.name = undefined;
  assert.equal(sheet.name, 'sheet1');
});

test('only direct worksheet replacement defaults an undefined name', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Original');
  const model = book.model;
  model.worksheets[0].name = undefined;
  sheet.model = model.worksheets[0];
  assert.equal(sheet.name, 'sheet1');
  assert.equal(model.worksheets[0].name, undefined);
  assert.throws(() => {
    book.model = model;
  }, RangeError);
  assert.equal(sheet.name, 'sheet1');
  assert.equal(book.getWorksheet(), sheet);
});

test('a streaming name reset retains a valid name and previously committed rows', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const first = writer.addWorksheet('Custom');
  const second = writer.addWorksheet('Sheet1');
  first.addRow([42]).commit();
  first.name = 'CUSTOM';
  assert.throws(() => {
    first.name = undefined;
  }, /Worksheet name already exists/);
  assert.equal(first.name, 'CUSTOM');
  second.name = undefined;
  first.name = undefined;
  await writer.commit();
  const loaded = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(
    loaded.worksheets.map((sheet) => sheet.name),
    ['sheet1', 'sheet2'],
  );
  assert.equal(loaded.getWorksheet('sheet1').getCell('A1').value, 42);
});

test('CSV defaults only an undefined sheet name and rejects invalid names before reading', async () => {
  const book = new Workbook();
  book.addWorksheet('First');
  let reads = 0;
  async function* source() {
    reads++;
    yield '42';
  }
  for (const sheetName of [null, '', false, 0]) {
    await assert.rejects(book.csv.read(source(), { sheetName }), RangeError);
    assert.equal(book.nextId, 2);
  }
  assert.equal(reads, 0);
  const sheet = await book.csv.read(source(), { sheetName: undefined });
  assert.equal(sheet.name, 'sheet2');
  assert.equal(sheet.getCell('A1').value, 42);
  assert.equal(reads, 1);
});

test('files and models with History and over-long sheet names open', async () => {
  const long = 'Existing Partner Full menu Expansion';
  const book = new Workbook();
  for (const name of ['One', 'Two', 'Three']) book.addWorksheet(name).addRow([name]);
  book.definedNames.add("'One'!$A$1", 'first');
  book.getWorksheet('One').pageSetup.printArea = 'A1:B2';
  const parts = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(parts['xl/workbook.xml']);
  for (const [from, to] of [
    ['One', long],
    ['Two', long.slice(0, 31)],
    ['Three', 'History'],
  ])
    xml = xml.replace(`name="${from}"`, `name="${to}"`).replaceAll(`'${from}'!`, `'${to}'!`);
  xml = xml.replace('>One!', `>'${long}'!`);
  parts['xl/workbook.xml'] = strToU8(xml);
  const bytes = zipSync(parts);
  const names = [long.slice(0, 29) + '_2', long.slice(0, 31), 'History'];
  const loaded = await new Workbook().xlsx.load(bytes);
  assert.deepEqual(
    loaded.worksheets.map((sheet) => sheet.name),
    names,
  );
  assert.deepEqual(loaded.definedNames.getRanges('first').ranges, [`'${names[0]}'!$A$1`]);
  assert.equal(loaded.worksheets[0].pageSetup.printArea, 'A1:B2');
  const history = loaded.getWorksheet('History');
  history.name = 'History';
  const again = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  assert.deepEqual(
    again.worksheets.map((sheet) => sheet.name),
    names,
  );
  const copy = new Workbook();
  copy.model = loaded.model;
  assert.equal(copy.getWorksheet('History').getCell('A1').value, 'Three');
  const model = book.model;
  model.worksheets[0].name = long;
  model.definedNames = [];
  copy.model = model;
  assert.equal(copy.worksheets[0].name, long.slice(0, 31));
  const streamed = [];
  for await (const sheet of new stream.xlsx.WorkbookReader(Readable.from([bytes]))) {
    for await (const row of sheet) assert.ok(row.number);
    streamed.push(sheet.name);
  }
  assert.deepEqual(streamed, [long, long.slice(0, 31), 'History']);
  assert.throws(() => copy.addWorksheet('History'), RangeError);
  assert.throws(() => (copy.worksheets[1].name = 'History'), RangeError);
});
