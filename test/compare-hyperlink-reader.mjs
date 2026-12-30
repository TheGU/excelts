#!/usr/bin/env node
// Compare streamed workbook hyperlink relationship handles with ExcelJS 4.4.0.
// Usage: node test/compare-hyperlink-reader.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { unzipSync } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const require = createRequire(resolve(prefix, 'package.json'));
assert.equal(require('exceljs/package.json').version, '4.4.0');
const ExcelJS = require('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function fixture(writer) {
  const book = new writer.Workbook();
  book.addWorksheet('Links').addRow([{ text: 'Visit', hyperlink: 'https://example.org/report' }]);
  const bytes = metadataFirst(await book.xlsx.writeBuffer());
  const parts = unzipSync(bytes);
  return { bytes, relationship: Buffer.from(parts['xl/worksheets/_rels/sheet1.xml.rels']) };
}

async function collect(lib, { bytes, relationship }, delivery, order, override, attempts = 50) {
  const options = { hyperlinks: 'emit', worksheets: 'emit', entries: 'emit' };
  const reader = new lib.stream.xlsx.WorkbookReader(
    Readable.from([bytes]),
    override ? {} : options,
  );
  const runOptions = override ? options : undefined;
  const events = [];
  async function consume(handle) {
    assert.equal(handle.id, '1');
    assert.equal(handle.workbook, reader);
    assert.equal(handle.options.hyperlinks, 'emit');
    if (!override || lib === ExcelJS) assert.equal(handle.options, reader.options);
    else assert.equal(reader.options.hyperlinks, 'ignore');
    handle.on('hyperlink', ({ type, rId, target, targetMode }) => {
      assert.equal(
        type,
        lib === ExcelJS ? lib.RelationshipType.Styles : lib.RelationshipType.Hyperlink,
      );
      events.push({ rId, target, targetMode });
    });
    handle.on('finished', () => events.push('done'));
    const chunks = [];
    if (order === 'read-first') await handle.read();
    for await (const chunk of handle.iterator) chunks.push(chunk);
    assert.deepEqual(
      Buffer.concat(chunks),
      order === 'read-first' ? Buffer.alloc(0) : relationship,
    );
    if (order === 'iterate-first') await handle.read();
    await handle.read();
    if (lib === ExcelJS) {
      assert.equal(handle.count, 0);
      assert.throws(() => handle.each(() => {}), TypeError);
    } else {
      assert.equal(handle.count, 1);
      const ids = [];
      handle.each((link) => ids.push(link.rId));
      assert.deepEqual(ids, ['rId1']);
    }
  }
  // ExcelJS drains each entry when parse advances. Begin consumption in
  // the callback and wait for both operations before comparing output.
  const handles = [];
  if (delivery === 'parse') {
    for await (const item of reader.parse(undefined, runOptions)) {
      if (item.eventType === 'worksheet') await item.value.read();
      if (item.eventType === 'hyperlinks') handles.push(await consume(item.value));
    }
  } else {
    reader.on('hyperlinks', (handle) => handles.push(consume(handle)));
    await reader.read(undefined, runOptions);
    await Promise.all(handles);
  }
  // ExcelJS sometimes misses the part, mostly on a busy machine. Read it again then.
  if (lib === ExcelJS && !handles.length && attempts > 1)
    return collect(lib, { bytes, relationship }, delivery, order, override, attempts - 1);
  assert.equal(handles.length, 1, `${lib === ExcelJS ? 'ExcelJS' : 'ExcelTS'} read no link part`);
  return events;
}

let checks = 0;
for (const writer of libraries) {
  const source = await fixture(writer);
  for (const delivery of ['parse', 'read'])
    for (const order of ['iterate-first', 'read-first'])
      for (const override of [false, true]) {
        const expected = ['done', 'done'];
        if (order === 'read-first')
          expected.unshift({
            rId: 'rId1',
            target: 'https://example.org/report',
            targetMode: 'External',
          });
        for (const lib of libraries) {
          assert.deepEqual(await collect(lib, source, delivery, order, override), expected);
          checks++;
        }
      }
}
console.log('Verified ' + checks + ' hyperlink reader deliveries');
