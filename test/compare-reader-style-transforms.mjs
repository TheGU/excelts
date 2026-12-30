#!/usr/bin/env node
// Classify isolated streaming reader style transforms against ExcelJS 4.4.0.
// Usage: node test/compare-reader-style-transforms.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';
import { metadataFirst } from './reader-fixture.mjs';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const parseSax = ref('exceljs/lib/utils/parse-sax');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

async function archive() {
  const book = new ExcelJS.Workbook();
  const sheet = book.addWorksheet('Probe');
  sheet.addRow([3.25, new Date('2024-01-02T03:04:05.000Z')]);
  return metadataFirst(Buffer.from(await book.xlsx.writeBuffer()));
}
const bytes = await archive();
const sourceXml = strFromU8(unzipSync(bytes)['xl/styles.xml']);
assert.match(sourceXml, /<cellXfs/);

const methods = [
  'init',
  'initIndex',
  'reset',
  'mergeModel',
  'parseOpen',
  'parseText',
  'parseClose',
  'parse',
  'parseStream',
];
const date = new Date('2024-01-02T03:04:05.000Z');
async function run(stage, method) {
  const Reader = ExcelJS.stream.xlsx.WorkbookReader;
  const reader = new Reader(Readable.from([bytes]), { styles: 'cache', sharedStrings: 'cache' });
  let view = reader.styles;
  let cell;
  if (stage === 'cached') {
    reader.on('worksheet', (sheet) =>
      sheet.on('row', (row) => {
        if (row.number === 1) cell = row.getCell(2);
      }),
    );
    await reader.read();
    view = reader.styles;
    assert.equal(cell.value.toISOString(), date.toISOString());
  }
  const label = `ExcelJS ${stage} ${method}`;
  // The codec switches from a registration index to a parsed lookup cache.
  const cached = stage === 'cached';
  assert.deepEqual(
    Object.keys(view).sort(),
    cached ? ['index', 'map', 'model', 'parser'] : ['index', 'map', 'model', 'weakMap'],
  );
  assert.equal(typeof view.map.font.parseOpen, 'function');
  assert.equal(view.model.styles.length, cached ? 2 : 1);
  if (cached) {
    assert.ok(Array.isArray(view.index.model));
    assert.equal(view.parser, undefined);
  } else {
    assert.ok(view.weakMap instanceof WeakMap);
    assert.equal(typeof view.index.style, 'object');
  }
  const before = view.xml;
  const input = () => Readable.from([Buffer.from(sourceXml)]);
  const ops = {
    init: () => view.init(),
    initIndex: () => view.initIndex(),
    reset: () => view.reset(),
    mergeModel: () => view.mergeModel({ probe: true }),
    parseOpen: () => view.parseOpen({ name: 'styleSheet', attributes: {} }),
    parseText: () => view.parseText(' '),
    parseClose: () => view.parseClose('styleSheet'),
    parse: () => view.parse(parseSax(input())),
    parseStream: () => view.parseStream(input()),
  };
  const result = await ops[method]();
  const expectedResult =
    method === 'parseOpen' ? true : method === 'parseClose' ? false : undefined;
  if (method === 'parse' || method === 'parseStream') {
    assert.equal(result, view.model, label);
    assert.equal(result.styles.length, 2, label);
  } else assert.equal(result, expectedResult, label);

  if (method === 'mergeModel') assert.equal(view.model.probe, true, label);
  const broken = method === 'reset' || (!cached && method === 'parseClose');
  const parsed = method === 'parse' || method === 'parseStream';
  if (broken) assert.throws(() => view.xml, TypeError, label);
  else if (parsed) assert.match(view.xml, /\[object Object\]/, label);
  else if (cached && method === 'init') assert.match(view.xml, /<cellXfs count="1">/, label);
  else assert.equal(view.xml, before, label);

  if (broken || (cached && (method === 'initIndex' || method === 'parseOpen')))
    assert.throws(() => view.getStyleModel(1), TypeError, label);
  else if (parsed || (cached && method !== 'init'))
    assert.equal(view.getStyleModel(1).numFmt, 'mm-dd-yy', label);
  else assert.equal(view.getStyleModel(1), null, label);
}

for (const stage of ['fresh', 'cached']) for (const method of methods) await run(stage, method);

for (const Reader of libraries) {
  const reader = new Reader.stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles: 'cache' });
  const values = [];
  for await (const sheet of reader)
    for await (const row of sheet) values.push([row.getCell(1).value, row.getCell(2).value]);
  assert.deepEqual(values, [[3.25, date]]);
  assert.equal(reader.styles.getStyleModel(1).numFmt, 'mm-dd-yy');
  const book = await new Reader.Workbook().xlsx.load(bytes);
  assert.equal(book.getWorksheet('Probe').getCell('A1').value, 3.25);
  assert.equal(book.getWorksheet('Probe').getCell('B1').value.toISOString(), date.toISOString());
}
console.log(
  `Checked ${methods.length} ExcelJS reader style transforms on fresh and cached views with ${libraries.length} libraries reading the saved workbook`,
);
