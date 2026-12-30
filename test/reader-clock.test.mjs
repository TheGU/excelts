import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Readable } from 'node:stream';
import { setTimeout as sleep } from 'node:timers/promises';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const hour = 3_600_000;

// Tests add time to the clock that the reader sees, so that no test waits.
function clock(t) {
  let extra = 0;
  const now = performance.now.bind(performance);
  t.mock.method(performance, 'now', () => now() + extra);
  return (ms) => (extra += ms);
}

async function sample() {
  const book = new Workbook();
  for (const name of ['One', 'Two']) {
    const sheet = book.addWorksheet(name);
    for (let n = 1; n <= 3; n++) sheet.addRow([n, 'text ' + n]);
    sheet.getCell('C1').value = { text: 'link', hyperlink: 'https://example.org/' };
  }
  return Buffer.from(await book.xlsx.writeBuffer());
}

const timeout = { code: 'LIMIT', limit: 'timeoutMs' };
const open = (source, options = {}) =>
  new stream.xlsx.WorkbookReader(Readable.from(source), {
    sharedStrings: 'emit',
    hyperlinks: 'emit',
    entries: 'emit',
    ...options,
  });

test('time between an item and the next request is not reading time', async (t) => {
  const pass = clock(t);
  const bytes = await sample();
  let rows = 0;
  for await (const sheet of open([bytes])) {
    pass(hour);
    for await (const _ of sheet) {
      rows++;
      pass(hour);
    }
    pass(hour);
  }
  assert.equal(rows, 6);
  const events = {};
  for await (const { eventType, value } of open([bytes]).parse()) {
    events[eventType] = (events[eventType] ?? 0) + 1;
    pass(hour);
    if (eventType === 'worksheet')
      for await (const batch of value.parse()) pass(batch.length * hour);
  }
  assert.deepEqual(events, { 'shared-strings': 4, worksheet: 2, hyperlinks: 2 });
  // Leaving a loop early hands the clock back to the reader.
  for await (const sheet of open([bytes])) {
    for await (const _ of sheet) {
      pass(hour);
      break;
    }
    pass(hour);
  }
});

test('time inside a listener is not reading time', async (t) => {
  const pass = clock(t);
  const reader = open([await sample()]);
  const seen = new Set();
  const visit = (name) => () => {
    seen.add(name);
    pass(hour);
  };
  for (const name of ['entry', 'shared-strings', 'hyperlinks', 'end']) reader.on(name, visit(name));
  reader.on('worksheet', (sheet) => {
    pass(hour);
    for (const name of ['row', 'hyperlink', 'finished']) sheet.on(name, visit(name));
  });
  await reader.read();
  assert.equal(seen.size, 7);
});

test('a listener can read its sheet slowly, but the read ends if it stops asking', async () => {
  const bytes = await sample();
  const limits = { timeoutMs: 1000 };
  const reader = open([bytes], { limits });
  let rows = 0;
  reader.on('worksheet', async (sheet) => {
    for await (const _ of sheet) {
      rows++;
      await sleep(250);
    }
  });
  await reader.read();
  assert.equal(rows, 6);
  const abandoned = open([bytes], { limits: { timeoutMs: 200 } });
  abandoned.on('worksheet', (sheet) => void sheet[Symbol.asyncIterator]().next());
  await assert.rejects(abandoned.read(), timeout);
});

test('a standalone worksheet reader has the same clock', async (t) => {
  const pass = clock(t);
  const xml = strFromU8(unzipSync(await sample())['xl/worksheets/sheet1.xml']);
  const direct = (entry) =>
    new stream.xlsx.WorksheetReader({ workbook: new Workbook(), id: 1, entry, options: {} });
  let rows = 0;
  for await (const _ of direct(Readable.from([xml]))) {
    rows++;
    pass(hour);
  }
  assert.equal(rows, 3);
  async function* late() {
    pass(hour);
    yield xml;
  }
  await assert.rejects(async () => {
    for await (const _ of direct(late()));
  }, timeout);
});

test('time spent waiting for input still counts', async (t) => {
  const pass = clock(t);
  const bytes = await sample();
  async function* late() {
    yield bytes.subarray(0, 100);
    pass(hour);
    yield bytes.subarray(100);
  }
  await assert.rejects(open(late()).read(), timeout);
  await assert.rejects(async () => {
    for await (const _ of open(late()));
  }, timeout);
  await assert.rejects(new Workbook().xlsx.read(late()), timeout);
});

test('a row fragment can wait for its next piece', async (t) => {
  const pass = clock(t);
  const writer = new stream.xlsx.WorkbookWriter({});
  const input = writer.addWorksheet('Rows').stream;
  await input.write('<row r="1"><c r="A1">');
  pass(hour);
  await input.write('<v>1</v>');
  pass(hour);
  await input.write('</c></row><row r="2"><c r="A2"><v>2</v></c></row>');
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.deepEqual(copy.worksheets[0].getSheetValues(), [, [, 1], [, 2]]);
});
