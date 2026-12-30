#!/usr/bin/env node
// Paired behavioral probes for ExcelJS and ExcelTS streaming XLSX readers.
// Usage: node test/compare-stream-reader.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const refPath = process.argv.find((arg, i) => i > 1 && arg !== '--reference');
if (!refPath) throw new Error('Pass the isolated ExcelJS package path');
const requireRef = createRequire(`${refPath}/package.json`);
const ExcelJS = requireRef('exceljs');
assert.equal(requireRef('exceljs/package.json').version, '4.4.0');

async function fixture() {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('Sparse');
  ws.getCell('B2').value = { text: 'linked', hyperlink: 'https://example.test' };
  ws.getCell('D5').value = 'shared';
  ws.getCell('F8').value = 'shared';
  ws.getCell('D5').numFmt = '0.00';
  return wb.xlsx.writeBuffer();
}
const data = await fixture();
const summary = (v) => (v && typeof v === 'object' ? JSON.parse(JSON.stringify(v)) : v);
async function probe(lib) {
  const Reader = lib.stream.xlsx.WorkbookReader;
  const reader = new Reader(Readable.from([data]), {
    styles: 'cache',
    sharedStrings: 'cache',
    hyperlinks: 'emit',
    entries: 'emit',
  });
  const iter = [];
  for await (const ws of reader) {
    const rows = [];
    for await (const row of ws)
      rows.push({ number: row.number, values: row.values, numFmt: row.getCell(4).numFmt });
    iter.push({ name: ws.name, id: ws.id, rows });
  }
  const events = [];
  const r2 = new Reader(Readable.from([data]), {
    styles: 'cache',
    sharedStrings: 'emit',
    hyperlinks: 'emit',
    entries: 'emit',
  });
  for (const event of ['entry', 'shared-strings', 'worksheet', 'hyperlinks', 'end', 'finished'])
    r2.on(event, (x) =>
      events.push({
        event,
        value:
          event === 'worksheet'
            ? { name: x.name, id: x.id }
            : event === 'hyperlinks'
              ? { id: x.id }
              : summary(x),
      }),
    );
  await r2.read();
  const parsed = [];
  for await (const item of new Reader(Readable.from([data]), {
    sharedStrings: 'emit',
    hyperlinks: 'emit',
  }).parse()) {
    if (item.eventType === 'worksheet') {
      const rows = [];
      for await (const row of item.value) rows.push(row.values);
      parsed.push(rows);
    } else if (item.eventType === 'hyperlinks') parsed.push({ hyperlinks: item.value.id });
    else parsed.push(item);
  }
  return { iter, events, parsed };
}
const ref = await probe(ExcelJS);
if (referenceOnly) console.log(JSON.stringify(ref, null, 2));
if (!referenceOnly) {
  const actual = await probe(await import('@thegu/excelts'));
  // ExcelJS emits raw shared strings from parse but skips the read callback.
  const isString = ({ event }) => event === 'shared-strings';
  assert.deepEqual(ref.events.filter(isString), []);
  assert.deepEqual(
    actual.events.filter(isString).map((item) => item.value),
    ref.parsed.filter((item) => 'index' in item),
  );
  assert.deepEqual({ ...actual, events: actual.events.filter((item) => !isString(item)) }, ref);
  console.log(
    'Verified sparse rows, styles, indexed strings, hyperlinks and event order including the extra string callbacks',
  );
}
