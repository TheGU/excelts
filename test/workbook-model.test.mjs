import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

async function sample() {
  const b = new Workbook();
  b.title = 'Sales';
  b.properties.date1904 = true;
  b.views = [{ activeTab: 0 }];
  const s = b.addWorksheet('Orders'),
    other = b.addWorksheet('Archive', { state: 'hidden' });
  s.columns = [
    { key: 'item', header: 'Item', width: 25 },
    { key: 'amount', header: 'Amount', width: 15 },
  ];
  s.getCell('A1').value = 'Edited';
  s.addRow({ item: 'Pen', amount: 3 });
  s.getCell('B2').note = 'Units';
  s.getCell('B2').name = 'Total';
  s.getCell('A3').value = new Date('2025-01-01');
  s.getCell('C2').value = { formula: 'B2*2', result: 6 };
  s.getCell('A5').value = 'Together';
  s.mergeCells('A5:C5');
  s.getCell('B5');
  s.views = [{ state: 'frozen', ySplit: 1 }];
  s.headerFooter = { oddHeader: 'Sales' };
  s.pageSetup = { orientation: 'landscape' };
  s.autoFilter = 'A1:B2';
  s.getRow(2).addPageBreak();
  s.getCell('B2').dataValidation = { type: 'whole', operator: 'greaterThan', formulae: [0] };
  s.addConditionalFormatting({ ref: 'B2:B3', rules: [{ type: 'dataBar' }] });
  s.addTable({ name: 'Stock', ref: 'F2', columns: [{ name: 'Id' }], rows: [[1]] });
  const id = b.addImage({ extension: 'png', buffer: new Uint8Array([1, 2, 3]) });
  s.addImage(id, 'G2:I4');
  other.addBackgroundImage(id);
  await s.protect('abc', { spinCount: 1, sort: true });
  return b;
}
test('workbook snapshots transfer sparse sheets, owned records, metadata and media', async () => {
  const original = await sample(),
    m = original.model;
  const b = new Workbook();
  b.model = m;
  m.worksheets[0].rows[0].cells[0].value = 'changed';
  m.media[0].buffer.fill(0);
  assert.equal(original.getWorksheet().getCell('A1').value, 'Edited');
  assert.equal(b.getWorksheet().getCell('A1').value, 'Edited');
  assert.equal(b.getWorksheet().getColumn('item').width, 25);
  assert.equal(b.getWorksheet().getCell('B5').master.address, 'A5');
  assert.equal(b.getWorksheet().getCell('B2').workbook, b);
  assert.equal(b.getWorksheet().getCell('B2').name, 'Total');
  assert.equal(b.getWorksheet().getCell('B2').note, 'Units');
  assert.equal(b.getWorksheet().getCell('C2').result, 6);
  assert.equal(b.getWorksheet().getCell('B2').dataValidation.type, 'whole');
  assert.equal(b.getWorksheet().conditionalFormattings.length, 1);
  assert.equal(b.getWorksheet().sheetProtection.sort, true);
  assert.equal(b.getWorksheet().getTable('Stock').rows[0][0], 1);
  assert.equal(b.getWorksheet().getImages()[0].range.tl.worksheet, b.getWorksheet());
  assert.equal(b.getWorksheet(2).getBackgroundImageId(), 0);
  assert.equal(b.getImage(0).buffer[0], 1);
  assert.equal(b.getWorksheet(2).state, 'hidden');
  assert.equal(b.title, 'Sales');
  assert.equal(b.properties.date1904, true);
  const copy = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  assert.equal(copy.getWorksheet().getCell('A3').value.toISOString(), '2025-01-01T00:00:00.000Z');
  assert.equal(copy.getWorksheet().getCell('B5').master.address, 'A5');
  assert.equal(copy.getWorksheet().rowBreaks.length, 1);
  assert.equal(copy.getWorksheet().getTable('Stock').name, 'Stock');
});
test('invalid workbook model references leave the previous graph intact', async () => {
  const b = await sample(),
    s = b.getWorksheet();
  for (const corrupt of [
    (m) => (m.worksheets[1].id = 1),
    (m) => (m.worksheets[1].name = 'orders'),
    (m) => (m.worksheets[0].media[0].imageId = 999),
    (m) => (m.worksheets[0].rows.find((r) => r.number === 5).cells[1].master = 'D1'),
    (m) => (m.media[0] = { extension: 'png', type: 'image', filename: 'untrusted-path.png' }),
    (m) => (m.definedNames[0].ranges = ['A1']),
    (m) => (m.worksheets[1].tables = m.worksheets[0].tables),
  ]) {
    const model = b.model;
    corrupt(model);
    assert.throws(() => {
      b.model = model;
    });
    assert.equal(b.getWorksheet(), s);
    assert.equal(s.getCell('B2').name, 'Total');
  }
});
test('worksheet replacement preserves the handle and validates before rebuilding children', async () => {
  const b = await sample(),
    s = b.getWorksheet(),
    old = s.getCell('B2');
  const invalid = s.model;
  invalid.rows.push(invalid.rows[0]);
  assert.throws(() => {
    s.model = invalid;
  });
  assert.equal(s.getCell('B2'), old);
  const updated = s.model;
  updated.name = 'Renamed';
  updated.rows.find((r) => r.number === 2).cells.find((c) => c.address === 'B2').value = 8;
  s.model = updated;
  assert.equal(b.getWorksheet('Renamed'), s);
  assert.equal(s.getCell('B2').value, 8);
  assert.equal(s.getCell('B2').name, 'Total');
  assert.equal(s.getCell('B2').worksheet, s);
  assert.equal(s.getImages().length, 1);
  assert.equal(s.getTables().length, 1);
  assert.equal(s.getCell('C5').master, s.getCell('A5'));
  assert.equal(s.rowBreaks.length, 1);
});

test('model sheets order tabs independently of worksheet data order and lookup', () => {
  const source = new Workbook();
  for (const name of ['North', 'South', 'West']) source.addWorksheet(name).addRow([name]);
  const model = source.model;
  model.sheets = [model.sheets[2], model.sheets[0], model.sheets[1]];
  const copy = new Workbook();
  copy.model = model;
  assert.deepEqual(
    copy.worksheets.map((s) => [s.name, s.id, s.orderNo, s.getCell('A1').value]),
    [
      ['West', 3, 0, 'West'],
      ['North', 1, 1, 'North'],
      ['South', 2, 2, 'South'],
    ],
  );
  assert.equal(copy.getWorksheet().name, 'North');
  assert.deepEqual(
    copy.model.worksheets.map((s) => s.id),
    [3, 1, 2],
  );
  assert.deepEqual(
    copy.model.sheets.map((s) => s.id),
    [3, 1, 2],
  );
  assert.deepEqual(
    source.worksheets.map((s) => s.id),
    [1, 2, 3],
  );
  const west = copy.getWorksheet(3);
  west.orderNo = 5;
  west.model = west.model;
  assert.equal(west.orderNo, 5);
  assert.equal(copy.addWorksheet('Next').orderNo, 6);
});

test('partial order descriptors take the first match and missing lists use worksheet IDs', () => {
  const book = new Workbook();
  for (const name of ['North', 'South', 'West']) book.addWorksheet(name);
  const model = book.model;
  model.sheets = [{ id: 2 }, { id: 2 }, { id: 1 }];
  book.model = model;
  assert.deepEqual(
    book.worksheets.map((s) => [s.id, s.orderNo]),
    [
      [3, -1],
      [2, 0],
      [1, 2],
    ],
  );
  delete model.sheets;
  model.worksheets.reverse();
  book.model = model;
  assert.deepEqual(
    book.worksheets.map((s) => [s.id, s.orderNo]),
    [
      [1, 0],
      [2, 0],
      [3, 0],
    ],
  );
  assert.equal(book.getWorksheet().name, 'North');
  assert.equal(book.addWorksheet('Next').orderNo, 1);
});

test('minimal workbook model defaults are independent of the replaced settings', async () => {
  const original = new Workbook();
  for (const name of ['North', 'South']) original.addWorksheet(name).addRow([name]);
  const worksheets = original.model.worksheets.reverse();
  const replacement = new Workbook();
  replacement.properties.date1904 = true;
  replacement.calcProperties.fullCalcOnLoad = false;
  replacement.views = [{ activeTab: 1 }];
  replacement.addWorksheet('Old').getCell('B1').name = 'OldValue';
  replacement.model = { worksheets, properties: {}, calcProperties: {} };
  assert.deepEqual(replacement.properties, { date1904: false });
  assert.deepEqual(replacement.calcProperties, { fullCalcOnLoad: true });
  assert.deepEqual(replacement.views, []);
  assert.deepEqual(replacement.definedNames.model, []);
  assert.deepEqual(
    replacement.model.sheets.map((s) => s.name),
    ['North', 'South'],
  );
  assert.deepEqual(
    worksheets.map((s) => s.name),
    ['South', 'North'],
  );
  const copy = await new Workbook().xlsx.load(await replacement.xlsx.writeBuffer());
  assert.deepEqual(
    copy.worksheets.map((s) => s.getCell('A1').value),
    ['North', 'South'],
  );
});

test('malformed workbook replacements cannot discard existing sheets or settings', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Original');
  const worksheets = book.model.worksheets;
  for (const input of [
    {},
    { sheets: [{ id: 1 }] },
    { worksheets, sheets: {} },
    { worksheets, sheets: [null] },
    { worksheets, calcProperties: { fullCalcOnLoad: 'yes' } },
    { worksheets, properties: { date1904: 'false' } },
  ]) {
    assert.throws(() => {
      book.model = input;
    });
    assert.equal(book.getWorksheet(), sheet);
    assert.equal(book.properties.date1904, false);
  }
});

test('workbook model uses the last definition for repeated names and preserves empty registration', () => {
  const original = new Workbook();
  original.addWorksheet('Data');
  const copy = new Workbook();
  copy.model = {
    ...original.model,
    definedNames: [
      { name: 'Unused', ranges: [] },
      { name: 'Quantity', ranges: ['Data!$D$7'] },
      { name: 'Quantity', ranges: ['Data!$C$1'] },
    ],
  };
  assert.deepEqual(Object.keys(copy.definedNames.matrixMap), ['Unused', 'Quantity']);
  assert.deepEqual(copy.model.definedNames, [{ name: 'Quantity', ranges: ['Data!$C$1'] }]);
  assert.equal(copy.getWorksheet().rowCount, 0);
});

test('copying a worksheet body keeps the receiving ID, visibility, tab position and name targets', async () => {
  const source = new Workbook();
  const original = source.addWorksheet('Source', { state: 'hidden' });
  original.getCell('B2').value = 77;
  original.mergeCells('B2:C2');
  original.addTable({ name: 'Incoming', ref: 'E2', columns: [{ name: 'Units' }], rows: [[45]] });
  const input = original.model;
  input.localDefinedNames = [{ name: 'Local', ranges: ['Source!$B$2'] }];
  const before = structuredClone(input);
  const book = new Workbook();
  const cover = book.addWorksheet('Cover');
  const tab = book.addWorksheet('Target', { state: 'veryHidden' });
  tab.orderNo = 4;
  const old = tab.getRow(2);
  old.getCell(2).value = 'original';
  old.getCell(2).name = 'TargetCell';
  cover.model = { ...cover.model, localDefinedNames: [{ name: 'Peer', ranges: ['Target!$B$2'] }] };
  tab.model = input;
  assert.equal(book.getWorksheet('Source'), tab);
  assert.equal(book.getWorksheet(1), cover);
  assert.equal(book.getWorksheet('Target'), undefined);
  assert.equal(book.getWorksheet(2), tab);
  assert.deepEqual([tab.id, tab.state, tab.orderNo], [2, 'veryHidden', 4]);
  assert.deepEqual(input, before);
  assert.notEqual(tab.getRow(2), old);
  assert.equal(old.getCell(2).value, 'original');
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const target of [book, loaded]) {
    const sheet = target.getWorksheet(2);
    assert.equal(sheet.name, 'Source');
    assert.equal(sheet.state, 'veryHidden');
    assert.equal(sheet.getCell('C2').master, sheet.getCell('B2'));
    assert.equal(sheet.getCell('C2').value, 77);
    assert.equal(sheet.getCell('B2').name, 'TargetCell');
    assert.equal(sheet.getTable('Incoming').name, 'Incoming');
    assert.deepEqual(sheet.model.localDefinedNames[0].ranges, ['Source!$B$2']);
    assert.deepEqual(target.getWorksheet('Cover').model.localDefinedNames[0].ranges, [
      'Source!$B$2',
    ]);
  }
  const full = new Workbook();
  full.model = source.model;
  assert.deepEqual([full.getWorksheet().id, full.getWorksheet().state], [1, 'hidden']);
});

test('omitted worksheet identity uses the target ID for default names and preserves hidden tabs', () => {
  const book = new Workbook();
  book.addWorksheet('Cover');
  const sheet = book.addWorksheet('Target', { state: 'hidden' });
  const { id, name, state, ...body } = sheet.model;
  sheet.model = body;
  assert.equal(sheet.name, 'sheet2');
  assert.deepEqual([sheet.id, sheet.state], [id, state]);
  sheet.model = { ...body, name, id: 5, state: 'visible' };
  assert.deepEqual([sheet.name, sheet.id, sheet.state], [name, id, state]);
  const source = new Workbook().addWorksheet('Source', { state: 'veryHidden' });
  book.getWorksheet('Cover').model = source.model;
  assert.equal(book.getWorksheet(1).state, 'visible');
});

test('invalid source identity, tab collisions and invalid bodies leave target content unchanged', () => {
  const book = new Workbook();
  const peer = book.addWorksheet('sheet2');
  peer.addTable({ name: 'Existing', ref: 'A1', columns: [{ name: 'One' }], rows: [[1]] });
  const target = book.addWorksheet('Target', { state: 'veryHidden' });
  const cell = target.getCell('B2');
  cell.value = 'Keep';
  const before = target.model;
  const replacement = new Workbook().addWorksheet('Next');
  replacement.getCell('A1').value = 'Changed';
  const input = replacement.model;
  for (const patch of [
    { id: 0 },
    { id: 1.5 },
    { id: '2' },
    { id: 0x100000000 },
    { name: undefined },
    { name: 'target' },
    { name: 'SHEET2' },
    { name: null },
    { state: 'invalid' },
    { rows: [...input.rows, ...input.rows] },
    { tables: peer.model.tables },
  ]) {
    assert.throws(() => {
      target.model = { ...input, ...patch };
    });
    assert.equal(target.getCell('B2'), cell);
    assert.deepEqual(target.model, before);
  }
});

function declaredSettings(tab) {
  const {
    id,
    name,
    properties,
    pageSetup,
    headerFooter,
    rowBreaks,
    views,
    autoFilter,
    media,
    merges,
  } = tab.model;
  return {
    id,
    name,
    properties,
    pageSetup,
    headerFooter,
    rowBreaks,
    views,
    autoFilter,
    media,
    merges,
  };
}

test('a settings-only worksheet model clears omitted sections and preserves settings', async () => {
  const source = new Workbook().addWorksheet('Layout');
  source.autoFilter = 'A1:C12';
  source.mergeCells('D5:F5');
  source.headerFooter = { oddHeader: '&CReport' };
  source.getCell('A1').value = 'not part of settings';
  const input = declaredSettings(source);
  const book = new Workbook();
  const tab = book.addWorksheet('Old');
  tab.getCell('B2').dataValidation = { type: 'list', formulae: ['"one,two"'] };
  tab.addTable({ name: 'ToRemove', ref: 'A2', columns: [{ name: 'Amount' }], rows: [[10]] });
  tab.addConditionalFormatting({ ref: 'A3', rules: [{ type: 'expression', formulae: ['A3>0'] }] });
  await tab.protect('');
  tab.model = input;
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const owner of [book, loaded]) {
    const copy = owner.getWorksheet('Layout');
    assert.equal(copy.getCell('A1').value, null);
    assert.equal(copy.getCell('A3').value, null);
    assert.equal(copy.getCell('B2').dataValidation, undefined);
    assert.equal(copy.getCell('F5').master.address, 'D5');
    assert.equal(copy.headerFooter.oddHeader, '&CReport');
    assert.equal(copy.autoFilter, 'A1:C12');
    assert.deepEqual(copy.getTables(), []);
    assert.deepEqual(copy.conditionalFormattings, []);
    assert.equal(copy.sheetProtection, null);
  }
  assert.equal('rows' in input, false);
  assert.equal(source.getCell('A1').value, 'not part of settings');
});

test('worksheet assignments require registered placements and leave the old graph intact on failure', () => {
  const book = new Workbook();
  const tab = book.addWorksheet('Old');
  const old = tab.getCell('B2');
  old.value = 42;
  const buffer = Uint8Array.of(1, 2, 3);
  const id = book.addImage({ extension: 'png', buffer });
  tab.addBackgroundImage(id);
  const before = tab.model;
  const input = declaredSettings(new Workbook().addWorksheet('New'));
  for (const type of ['image', 'background']) {
    assert.throws(() => {
      tab.model = { ...input, media: [{ type, name: 'image1', extension: 'png', buffer }] };
    }, /registered image ID/);
    assert.throws(() => {
      tab.model = { ...input, media: [{ type, imageId: 8 }] };
    }, /Unknown workbook image/);
    assert.deepEqual(tab.model, before);
    assert.equal(tab.getCell('B2'), old);
    assert.equal(book.media.length, 1);
  }
  tab.model = { ...input, media: [{ type: 'background', imageId: id }] };
  assert.equal(tab.getBackgroundImageId(), id);
  assert.equal(tab.name, 'New');
});

test('live worksheet inputs preserve shared workbook edits, names, registrations and tab order', async () => {
  const source = new Workbook();
  const first = source.addWorksheet('First', { state: 'veryHidden' });
  const second = source.addWorksheet('Second');
  const shared = { bold: true };
  first.getCell('B2').value = 42;
  first.getCell('B2').name = 'Cost';
  first.getCell('B2').font = second.getCell('A1').font = shared;
  second.getCell('A1').value = 1;
  first.addImage(source.addImage({ extension: 'png', buffer: Uint8Array.of(1, 2) }), 'D2:E4');
  const book = new Workbook();
  book.model = { ...source.model, worksheets: source.worksheets, sheets: [second, first] };
  const copy = book.getWorksheet(1);
  copy.getCell('B2').font.bold = false;
  assert.equal(book.getWorksheet(2).getCell('A1').font.bold, false);
  assert.equal(first.getCell('B2').font.bold, true);
  for (const target of [book, await new Workbook().xlsx.load(await book.xlsx.writeBuffer())]) {
    assert.deepEqual(
      target.worksheets.map((s) => s.name),
      ['Second', 'First'],
    );
    const tab = target.getWorksheet('First');
    assert.equal(tab.state, 'veryHidden');
    assert.equal(tab.getCell('B2').value, 42);
    assert.equal(tab.getCell('B2').name, 'Cost');
    assert.equal(tab.getImages()[0].imageId, 0);
  }
});

test('live sheet inputs read each model once and reject invalid media before publication', () => {
  const original = new Workbook().addWorksheet('Data');
  original.getCell('A1').value = 17;
  let reads = 0;
  const live = {
    id: original.id,
    name: original.name,
    state: original.state,
    getRow() {
      throw new Error('Do not read rows');
    },
    get model() {
      reads++;
      return original.model;
    },
  };
  const book = new Workbook();
  book.model = { worksheets: [live] };
  assert.equal(reads, 1);
  const target = book.getWorksheet();
  assert.equal(target.getCell('A1').value, 17);
  for (const patch of [
    { type: 'background' },
    { extension: '../other' },
    { filename: 'untrusted.png' },
    { index: 4 },
  ]) {
    assert.throws(() => {
      book.model = {
        worksheets: [live],
        media: [
          { type: 'image', extension: 'png', name: 'image1', buffer: Uint8Array.of(1), ...patch },
        ],
      };
    });
    assert.equal(book.getWorksheet(), target);
  }
});
