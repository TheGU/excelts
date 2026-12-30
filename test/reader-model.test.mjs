import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

async function sample() {
  const book = new Workbook();
  book.properties.date1904 = true;
  book.views = [{ activeTab: 1 }];
  const hidden = book.addWorksheet('Hidden', { state: 'hidden' });
  hidden.getCell('A1').value = 'data';
  book.addWorksheet('Other').getCell('B2').name = 'VisibleCell';
  return metadataFirst(await book.xlsx.writeBuffer());
}
const input = (data) => Readable.from([data]);
const readerFor = (data, options) => new stream.xlsx.WorkbookReader(input(data), options);

test('reader publishes detached metadata after the workbook entry without retaining worksheets', async () => {
  const bytes = await sample();
  const reader = readerFor(bytes, {
    entries: 'emit',
    limits: { maxWorksheets: 2, maxDefinedRanges: 1 },
  });
  const expected = await new Workbook().xlsx.parseWorkbook(
    input(unzipSync(bytes)['xl/workbook.xml']),
  );
  assert.equal(reader.model, undefined);
  let entries = 0;
  reader.on('entry', (e) => {
    if (e.type === 'workbook') {
      entries++;
      assert.equal(reader.model, undefined);
    }
  });
  const tabs = [];
  for await (const sheet of reader) {
    tabs.push(sheet.name);
    const view = reader.model;
    assert.deepEqual(view, expected);
    view.sheets[1].name = 'Wrong';
    view.views[0].activeTab = 42;
    view.definedNames[0].ranges.length = 0;
    view.properties.date1904 = false;
    for await (const row of sheet)
      if (sheet.name === 'Hidden') assert.equal(row.getCell(1).value, 'data');
  }
  assert.equal(entries, 1);
  assert.deepEqual(tabs, ['Hidden', 'Other']);
  assert.deepEqual(reader.model, expected);
  assert.equal(reader.properties.date1904, true);
  assert.deepEqual(reader.worksheets, []);
  assert.equal('worksheets' in reader.model, false);
});

test('a fresh parse resets prior metadata, including ignored sheets and invalid workbooks', async () => {
  const reader = readerFor(await sample(), { worksheets: 'ignore' });
  await reader.read();
  assert.equal(reader.model.sheets.length, 2);
  const book = new Workbook();
  book.addWorksheet('Next').addRow([1]);
  await reader.read(input(await book.xlsx.writeBuffer()));
  assert.deepEqual(
    reader.model.sheets.map((s) => s.name),
    ['Next'],
  );
  assert.equal(reader.model.views, undefined);
  assert.equal(reader.model.definedNames, undefined);
  await assert.rejects(reader.read(input(new Uint8Array([0]))));
  assert.equal(reader.model, undefined);
});

test('metadata validation uses the archive budget before emitting the first entry', async () => {
  const files = unzipSync(await sample());
  const path = 'xl/workbook.xml';
  files[path] = strToU8(strFromU8(files[path]).replace('Other!$B$2', 'Other!$B$2,Other!$C$3'));
  const reader = readerFor(zipSync(files), { entries: 'emit', limits: { maxDefinedRanges: 1 } });
  const events = [];
  reader.on('entry', (e) => events.push(e));
  await assert.rejects(reader.read(), { code: 'LIMIT', limit: 'maxDefinedRanges' });
  assert.equal(reader.model, undefined);
  assert.deepEqual(events, []);
});

test('metadata follows the workbook entry even when a worksheet is delivered first', async () => {
  const parts = unzipSync(await sample());
  const path = 'xl/workbook.xml';
  const workbook = parts[path];
  delete parts[path];
  const reader = readerFor(zipSync({ ...parts, [path]: workbook }), { entries: 'emit' });
  const events = [];
  reader.on('entry', ({ type }) => {
    if (type === 'workbook' || type === 'worksheet')
      events.push([type, reader.model?.sheets.length]);
  });
  for await (const sheet of reader) await sheet.read();
  assert.deepEqual(events, [
    ['worksheet', undefined],
    ['worksheet', undefined],
    ['workbook', undefined],
  ]);
  assert.equal(reader.model.sheets.length, 2);
});

test('assigning metadata copies both ways and cannot redirect a later worksheet', async () => {
  const reader = readerFor(await sample());
  const seen = [];
  for await (const sheet of reader) {
    seen.push(sheet.name);
    if (sheet.name === 'Hidden') {
      const model = reader.model;
      model.sheets[1].name = 'Detached';
      reader.model = model;
      model.sheets.length = 0;
      assert.equal(reader.model.sheets[1].name, 'Detached');
    }
    await sheet.read();
  }
  assert.deepEqual(seen, ['Hidden', 'Other']);
  reader.model = undefined;
  assert.equal(reader.model, undefined);
});

test('an assigned document remains detached until the incoming workbook entry replaces it', async () => {
  const fixture = new Workbook();
  const tab = fixture.addWorksheet('Manual');
  tab.getCell('B2').value = 12;
  const reader = readerFor(await sample(), { entries: 'emit' });
  reader.model = { worksheets: fixture.worksheets };
  tab.getCell('B2').value = 90;
  const snapshot = reader.model;
  assert.equal(snapshot.worksheets[0].rows[0].cells[0].value, 12);
  snapshot.worksheets.length = 0;
  const events = [];
  reader.on('entry', ({ type }) => {
    if (type === 'workbook') events.push(reader.model.worksheets[0].name);
  });
  for await (const sheet of reader) {
    events.push(sheet.name);
    assert.equal('worksheets' in reader.model, false);
    assert.equal(reader.model.sheets[0].name, 'Hidden');
    await sheet.read();
  }
  assert.deepEqual(events, ['Manual', 'Hidden', 'Other']);
  assert.deepEqual(reader.worksheets, []);
  reader.model = fixture.model;
  assert.equal(reader.model.worksheets[0].rows[0].cells[0].value, 90);
  assert.throws(() => {
    reader.model = { worksheets: fixture.worksheets, themes: ['invalid'] };
  });
  assert.equal(reader.model.sheets[0].name, 'Manual');
  reader.model = undefined;
  assert.equal(reader.model, undefined);
});

test('a document assigned between sheets cannot change later names or retain streamed rows', async () => {
  const fixture = new Workbook();
  fixture.addWorksheet('Manual').getCell('A1').value = 'local';
  const reader = readerFor(await sample());
  const names = [];
  for await (const sheet of reader) {
    names.push(sheet.name);
    if (sheet.name === 'Hidden') reader.model = fixture.model;
    await sheet.read();
  }
  assert.deepEqual(names, ['Hidden', 'Other']);
  assert.equal(reader.model.worksheets[0].rows[0].cells[0].value, 'local');
  assert.deepEqual(reader.worksheets, []);
  await assert.rejects(reader.read(input(Uint8Array.of(1))));
  assert.equal(reader.model.sheets[0].name, 'Manual');
  await reader.read(input(await sample()), { worksheets: 'ignore' });
  assert.equal('worksheets' in reader.model, false);
  assert.equal(reader.model.sheets[1].name, 'Other');
});

test('assigned worksheet lists stay independent of registered and streamed worksheets', async () => {
  const reader = readerFor(await sample());
  const owner = new Workbook();
  const list = [owner.addWorksheet('Manual')];
  reader.worksheets = list;
  const registered = reader.addWorksheet('Manual');
  assert.equal(reader.getWorksheet(1), registered);
  assert.equal(reader.worksheets, list);
  const names = [];
  for await (const sheet of reader) {
    names.push(sheet.name);
    list.length = 0;
    await sheet.read();
  }
  assert.deepEqual(names, ['Hidden', 'Other']);
  assert.equal(reader.worksheets, list);
  assert.equal(reader.getWorksheet(1), registered);
  assert.throws(() => {
    reader.worksheets = {};
  }, TypeError);
  assert.equal(reader.worksheets, list);
  reader.worksheets = undefined;
  assert.deepEqual(reader.worksheets, [registered]);
});
