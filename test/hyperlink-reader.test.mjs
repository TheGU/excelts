import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import test from 'node:test';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';
import { Workbook, stream, RelationshipType } from 'excelts';

const path = 'xl/worksheets/_rels/sheet1.xml.rels';
const target = 'https://example.org/report?year=2025&item=2';
async function sample() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Links');
  sheet.getCell('A1').value = { text: 'Visit', hyperlink: target };
  sheet.getCell('A2').value = { text: 'Other', hyperlink: 'https://example.org/other' };
  sheet.getCell('A3').note = 'Comment';
  return book.xlsx.writeBuffer();
}
function open(bytes, options = {}) {
  return new stream.xlsx.WorkbookReader(Readable.from([bytes]), { hyperlinks: 'emit', ...options });
}
async function bytesOf(iterator) {
  const chunks = [];
  for await (const chunk of iterator) chunks.push(chunk);
  return Buffer.concat(chunks);
}
async function fromEvent(book) {
  const handles = [];
  book.on('hyperlinks', (value) => handles.push(value));
  await book.read();
  assert.equal(handles.length, 1);
  return handles[0];
}

test('relationship XML is available after archive cleanup and shares consumption with read', async () => {
  const bytes = await sample();
  const reader = open(bytes);
  const links = await fromEvent(reader);
  assert.equal(links.workbook, reader);
  assert.equal(links.options, reader.options);
  assert.equal(links.id, '1');
  assert.equal(links.count, 2);
  const original = unzipSync(bytes)[path];
  const raw = await bytesOf(links.iterator);
  assert.deepEqual(raw, Buffer.from(original));
  const events = [];
  links.on('hyperlink', (value) => events.push(value));
  links.on('finished', () => events.push('done'));
  await links.read();
  await links.read();
  assert.deepEqual(events, ['done', 'done']);
  const targets = [];
  links.each((link) => targets.push(link.target));
  assert.deepEqual(targets, [target, 'https://example.org/other']);
});

test('read consumes one source, reports external targets once and retains validated lookups', async () => {
  const bytes = await sample();
  const links = await fromEvent(open(bytes));
  const events = [];
  links.on('hyperlink', (link) => events.push(link));
  links.on('finished', () => events.push('done'));
  await links.read();
  assert.equal((await bytesOf(links.iterator)).length, 0);
  await links.read();
  assert.deepEqual(events, [
    { type: RelationshipType.Hyperlink, rId: 'rId3', target, targetMode: 'External' },
    {
      type: RelationshipType.Hyperlink,
      rId: 'rId4',
      target: 'https://example.org/other',
      targetMode: 'External',
    },
    'done',
    'done',
  ]);
  assert.equal(links.count, 2);
});

test('relationship handles keep the options for their own parse and work after early return', async () => {
  const bytes = await sample();
  const reader = open(bytes, { hyperlinks: 'ignore' });
  const options = { worksheets: 'ignore', hyperlinks: 'emit', entries: 'emit' };
  let links;
  for await (const event of reader.parse(undefined, options)) {
    if (event.eventType === 'hyperlinks') {
      links = event.value;
      break;
    }
  }
  options.hyperlinks = 'ignore';
  assert.equal(links.workbook, reader);
  assert.equal(links.options.hyperlinks, 'emit');
  assert.equal(reader.options.hyperlinks, 'ignore');
  assert.equal(Object.isFrozen(links.options), true);
  await reader.read(Readable.from([bytes]));
  assert.deepEqual(await bytesOf(links.iterator), Buffer.from(unzipSync(bytes)[path]));
});

test('closing a relationship iterator prevents replay and leaves the next sheet independent', async () => {
  const book = new Workbook();
  for (const name of ['First', 'Second'])
    book.addWorksheet(name).getCell('A1').value = {
      text: name,
      hyperlink: 'https://example.org/' + name,
    };
  const handles = [];
  for await (const event of open(await book.xlsx.writeBuffer(), { worksheets: 'ignore' }).parse()) {
    if (event.eventType === 'hyperlinks') handles.push(event.value);
  }
  assert.equal(handles.length, 2);
  await handles[0].iterator.return();
  const targets = [];
  for (const links of handles) {
    links.on('hyperlink', (link) => targets.push(link.target));
    await links.read();
  }
  assert.deepEqual(targets, ['https://example.org/Second']);
});

test('link XML is validated and charged to the expansion budget only once', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Many links');
  for (let i = 0; i < 100; i++)
    sheet.addRow([{ text: 'Visit', hyperlink: target + '#' + 'x'.repeat(170) + i }]);
  const bytes = await book.xlsx.writeBuffer();
  const files = unzipSync(bytes);
  const maxExpandedBytes = Object.values(files).reduce((n, part) => n + part.length, 0);
  assert.ok(files[path].length > maxExpandedBytes / 2);
  const links = await fromEvent(open(bytes, { limits: { maxExpandedBytes } }));
  assert.deepEqual(await bytesOf(links.iterator), Buffer.from(files[path]));
  const source = strFromU8(files[path]);
  const invalid = source.replace('TargetMode="External"', 'TargetMode="Internal"');
  assert.notEqual(source, invalid);
  const reader = open(zipSync({ ...files, [path]: strToU8(invalid) }));
  let exposed = false;
  reader.on('hyperlinks', () => {
    exposed = true;
  });
  await assert.rejects(reader.read(), { code: 'PACKAGE' });
  assert.equal(exposed, false);
});
