#!/usr/bin/env node
// Compare streaming reader style views with the original styles XML.
// Usage: node test/compare-reader-styles-xml.mjs /tmp/excelts-reference [--reference]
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
const XmlStream = ref('exceljs/lib/utils/xml-stream');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

function snapshot(styles, stage) {
  const xml = styles.xml;
  assert.equal(typeof xml, 'string', `${stage}: styles.xml is a string`);
  assert.equal(styles.toXml(), xml, `${stage}: toXml agrees`);
  assert.equal(styles.toXml(null), xml, `${stage}: toXml(null) agrees`);
  const sink = new XmlStream();
  assert.equal(styles.render(sink), undefined, `${stage}: render return`);
  assert.equal(sink.xml, xml, `${stage}: render XML`);
  const opaque = new Proxy(Object.freeze({}), {
    get() {
      assert.fail(`${stage}: unexpected transform input access`);
    },
  });
  assert.equal(styles.prepare(opaque, opaque), undefined, `${stage}: prepare return`);
  assert.equal(styles.reconcile(opaque, opaque), undefined, `${stage}: reconcile return`);
  assert.equal(styles.xml, xml, `${stage}: hooks preserve XML`);
  return xml;
}

async function archive(Writer) {
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Styled');
  sheet.getCell('A1').value = 12.34567;
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('A1').numFmt = '0.00000';
  sheet.getCell('B1').value = 'shared text';
  return Buffer.from(await book.xlsx.writeBuffer({ useSharedStrings: true }));
}

async function read(Reader, bytes, mode, expectedStylesXml) {
  const reader = new Reader(Readable.from([metadataFirst(bytes)]), {
    entries: 'emit',
    sharedStrings: 'cache',
    styles: mode,
    worksheets: 'emit',
  });
  const initial = reader.styles;
  const initialXml = snapshot(initial, `${mode}: initial`);
  const timeline = [];
  let cell;
  reader.on('entry', (entry) => {
    if (entry.type === 'workbook' || entry.type === 'styles') {
      timeline.push([entry.type, reader.styles === initial]);
      assert.equal(reader.styles, initial, `${entry.type} entry preserves initial styles view`);
    }
    if (entry.type === 'worksheet') {
      timeline.push(['worksheet', reader.styles !== initial]);
      if (mode === 'cache') assert.notEqual(reader.styles, initial);
      else assert.equal(reader.styles, initial);
    }
  });
  reader.on('worksheet', (sheet) => {
    if (mode === 'cache') assert.notEqual(reader.styles, initial);
    else assert.equal(reader.styles, initial);
    sheet.on('row', (row) => {
      if (row.number === 1) cell = row.getCell(1);
    });
  });
  reader.on('end', () => {
    if (mode === 'cache') assert.notEqual(reader.styles, initial);
    else assert.equal(reader.styles, initial);
    timeline.push(['end', reader.styles !== initial]);
  });
  await reader.read();
  assert.deepEqual(timeline, [
    ['workbook', true],
    ['styles', true],
    ['worksheet', mode === 'cache'],
    ['end', mode === 'cache'],
  ]);
  assert.equal(cell.value, 12.34567);
  assert.equal(initial.xml, initialXml);
  if (mode === 'cache') {
    const xml = snapshot(reader.styles, 'cached reader styles');
    if (Reader === ExcelJS.stream.xlsx.WorkbookReader)
      assert.match(
        xml,
        /\[object Object\]/,
        'ExcelJS cached XML exposes its object stringification',
      );
    else assert.equal(xml, expectedStylesXml, 'ExcelTS retains original styles XML bytes as UTF-8');
    assert.equal(cell.font.bold, true);
    assert.equal(cell.numFmt, '0.00000');
  } else {
    const xml = snapshot(reader.styles, 'ignored reader styles');
    assert.doesNotMatch(xml, /0\.00000/, 'ignored view does not expose input format text');
  }
}

for (const Writer of libraries) {
  const bytes = await archive(Writer);
  const sourceXml = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(sourceXml, /formatCode="0\.00000"/);
  for (const ReaderLib of libraries) {
    const Reader = ReaderLib.stream.xlsx.WorkbookReader;
    for (const mode of ['cache', 'ignore']) await read(Reader, bytes, mode, sourceXml);
  }
}
console.log(
  `Verified reader styles XML and entry timing across ${2 * libraries.length ** 2} transfers`,
);
