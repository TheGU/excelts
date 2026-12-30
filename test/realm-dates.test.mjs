import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import { Workbook, ValueType, stream } from '@thegu/excelts';
import { browserScript } from './browser-vm.mjs';

const iso = '2024-02-03T04:05:06.000Z';
const foreign = () => runInNewContext('new Date(stamp)', { stamp: iso });

function populate(book, stamp) {
  const sheet = book.addWorksheet('Dates');
  book.created = book.modified = book.revision = stamp;
  sheet.addRow([stamp, { formula: 'A1', result: stamp }]);
  sheet.getCell('C1').dataValidation = { type: 'date', operator: 'equal', formulae: [stamp] };
  sheet.addTable({ name: 'Records', ref: 'D1', columns: [{ name: 'When' }], rows: [[stamp]] });
  return sheet;
}

function checkCopy(sheet) {
  const value = sheet.getCell('A1').value;
  assert.equal(value.toISOString(), iso);
  assert.equal(sheet.getCell('B1').result, value);
  assert.equal(sheet.getCell('C1').dataValidation.formulae[0], value);
  assert.equal(sheet.getCell('D2').value.toISOString(), iso);
  assert.equal(sheet.getTable('Records').model.rows[0][0].toISOString(), iso);
  return value;
}

test('the browser bundle keeps aliases when the host clones a model in a different context', () => {
  const api = browserScript('./dist/excelts.js').api;
  for (const host of [false, true]) {
    const book = new api.Workbook();
    const stamp = host ? new Date(iso) : book.created;
    stamp.setTime(Date.parse(iso));
    const source = populate(book, stamp);
    const snapshot = book.model;
    const copy = new api.Workbook();
    copy.model = snapshot;
    const cloned = checkCopy(copy.getWorksheet());
    assert.equal(cloned, copy.created);
    assert.equal(cloned, copy.revision);
    const single = new api.Workbook().addWorksheet();
    single.model = source.model;
    const standalone = checkCopy(single);
    cloned.setUTCFullYear(2030);
    for (const date of [stamp, snapshot.created, standalone]) assert.equal(date.toISOString(), iso);
    assert.equal(copy.getWorksheet().getCell('B1').result.getUTCFullYear(), 2030);
  }
});

for (const date1904 of [false, true]) {
  test(`foreign dates are live until capture and retain the calendar across two saves (1904=${date1904})`, async () => {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const stamp = foreign();
    assert.equal(stamp instanceof Date, false);
    const sheet = populate(book, stamp);
    const direct = sheet.getCell('A1');
    assert.equal(direct.value, stamp);
    assert.equal(direct.type, ValueType.Date);
    assert.equal(sheet.getCell('B1').effectiveType, ValueType.Date);
    assert.equal(sheet.getCell('B1').result, stamp);
    assert.equal(direct.toCsvString(), iso);
    const model = book.model;
    assert.equal(model.created, model.worksheets[0].rows[0].cells[0].value);
    assert.notEqual(model.created, stamp);
    stamp.setUTCFullYear(2026);
    assert.equal(direct.value.getUTCFullYear(), 2026);
    assert.equal(sheet.getCell('B1').result.getUTCFullYear(), 2026);
    assert.equal(model.created.toISOString(), iso);
    const csv = await book.csv.writeBuffer({ dateUTC: true, dateFormat: 'YYYY-MM-DD' });
    assert.match(new TextDecoder().decode(csv), /^2026-02-03,2026-02-03/);
    let current = book;
    for (let i = 0; i < 2; i++) {
      current = await new Workbook().xlsx.load(await current.xlsx.writeBuffer());
      assert.equal(current.properties.date1904, date1904);
      const out = current.getWorksheet();
      for (const date of [
        current.created,
        out.getCell('A1').value,
        out.getCell('B1').result,
        out.getCell('C1').dataValidation.formulae[0],
      ])
        assert.equal(date.toISOString(), stamp.toISOString());
      assert.equal(out.getCell('D2').value.toISOString(), iso);
    }
  });
}

test('native dates ignore overridden methods and reject impostors without coercion', async () => {
  const stamp = foreign();
  const fail = () => {
    throw Error('unexpected date method');
  };
  stamp.getTime = stamp.toISOString = stamp.valueOf = fail;
  Object.defineProperty(stamp, Symbol.toStringTag, { get: fail });
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  book.created = book.revision = cell.value = stamp;
  assert.equal(cell.toCsvString(), iso);
  assert.equal(book.model.created.toISOString(), iso);
  const out = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(out.created.toISOString(), iso);
  assert.equal(out.getWorksheet().getCell('A1').value.toISOString(), iso);
  for (const fake of [
    Object.create(Date.prototype),
    { [Symbol.toStringTag]: 'Date', getTime: fail, valueOf: fail },
    runInNewContext('new Date(NaN)'),
  ]) {
    assert.throws(() => {
      cell.value = fake;
    }, /date|cell value/i);
    assert.throws(() => {
      cell.value = { formula: 'A1', result: fake };
    }, /date/i);
    assert.throws(() => {
      cell.dataValidation = { type: 'date', operator: 'equal', formulae: [fake] };
    }, /validation/i);
    assert.equal(cell.value, stamp);
  }
});

test('foreign calendar checks apply on assignment, live edits and model restore', async () => {
  const book = new Workbook();
  const stamp = foreign();
  const cell = book.addWorksheet().getCell('A1');
  cell.value = stamp;
  const model = book.model;
  stamp.setTime(NaN);
  assert.throws(() => book.model, /date/i);
  await assert.rejects(book.xlsx.writeBuffer(), /date/i);
  await assert.rejects(book.csv.writeBuffer(), /date/i);
  model.created = model.worksheets[0].rows[0].cells[0].value = stamp;
  assert.throws(() => {
    book.model = model;
  }, /date/i);
  assert.equal(book.getWorksheet().getCell('A1'), cell);
  stamp.setTime(Date.parse(iso));
  assert.equal(cell.toCsvString(), iso);
});

test('streaming writer metadata and committed rows accept foreign dates', async () => {
  const stamp = foreign();
  const book = new stream.xlsx.WorkbookWriter({
    useStyles: true,
    created: stamp,
    lastPrinted: stamp,
  });
  const sheet = book.addWorksheet();
  sheet.addRow([stamp, { formula: 'A1', result: stamp }]).commit();
  stamp.setUTCFullYear(2026);
  await book.commit();
  const out = await new Workbook().xlsx.load(book.stream.read());
  assert.equal(out.getWorksheet().getCell('A1').value.toISOString(), iso);
  assert.equal(out.getWorksheet().getCell('B1').result.toISOString(), iso);
  assert.equal(out.created.getUTCFullYear(), 2026);
});

test('table body and total dates from another context stay independent until commit', () => {
  const sheet = new Workbook().addWorksheet();
  const stamp = foreign();
  const table = sheet.addTable({
    name: 'Dates',
    ref: 'A1',
    totalsRow: true,
    columns: [{ name: 'Start' }, { name: 'End', totalsRowFunction: 'max', totalsRowResult: stamp }],
    rows: [[stamp, { formula: 'A2', result: stamp }]],
  });
  stamp.setUTCFullYear(2027);
  assert.equal(sheet.getCell('A2').value.toISOString(), iso);
  assert.equal(sheet.getCell('B3').result.toISOString(), iso);
  table.rows[0][0] = stamp;
  table.getColumn(1).totalsRowResult = stamp;
  table.commit();
  assert.equal(sheet.getCell('A2').value.getUTCFullYear(), 2027);
  assert.equal(sheet.getCell('B3').result.getUTCFullYear(), 2027);
  stamp.setTime(NaN);
  assert.equal(table.rows[0][0].getUTCFullYear(), 2027);
  table.rows[0][0] = stamp;
  assert.throws(() => table.commit(), /date/i);
  assert.equal(sheet.getCell('A2').value.getUTCFullYear(), 2027);
});

test('CSV callbacks receive detached local dates from foreign direct and cached values', async () => {
  const book = new Workbook();
  const stamp = foreign();
  book.addWorksheet().addRow([stamp, { formula: 'A1', result: stamp }]);
  const bytes = await book.csv.writeBuffer({
    map(value) {
      const date = value.result ?? value;
      assert.ok(date instanceof Date);
      date.setUTCFullYear(2030);
      return date.toISOString().slice(0, 10);
    },
  });
  assert.equal(new TextDecoder().decode(bytes), '2030-02-03,2030-02-03');
  assert.equal(stamp.toISOString(), iso);
});
