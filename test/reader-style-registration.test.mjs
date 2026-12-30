import assert from 'node:assert/strict';
import test from 'node:test';
import { Readable } from 'node:stream';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream, ValueType } from '@thegu/excelts';
import { metadataFirst } from './reader-fixture.mjs';

const path = 'xl/styles.xml';
const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const reader = (bytes, styles = 'cache') =>
  new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
async function fixture({ custom = true, dxf = true } = {}) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Styled');
  const cell = sheet.addRow([123, 'text']).getCell(1);
  cell.font = { bold: true };
  if (custom) cell.numFmt = '0.00000';
  if (dxf)
    sheet.addConditionalFormatting({
      ref: 'A1',
      rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } }],
    });
  return metadataFirst(await book.xlsx.writeBuffer());
}

test('reader registration is local to the initial view and cannot supply row styles', async () => {
  const bytes = await fixture();
  const owner = reader(bytes, 'ignore');
  const view = owner.styles;
  const empty = view.xml;
  assert.equal(view.addStyleModel({}, ValueType.Date), 1);
  assert.equal(view.addStyleModel({ numFmt: 'mm-dd-yy' }), 1);
  assert.equal(view.getStyleModel(1).numFmt, 'mm-dd-yy');
  const input = { font: { italic: true }, numFmt: '0.0000000' };
  assert.equal(view.addDxfStyle(input), 0);
  assert.equal(view.addDxfStyle(input), 1);
  input.font.italic = false;
  assert.equal(view.getDxfStyle(0).numFmtId, 164);
  assert.equal(view.getDxfStyle(1).font.italic, true);
  assert.notEqual(view.xml, empty);
  assert.equal(JSON.stringify(view), '{}');
  assert.equal(reader(bytes).styles.xml, empty);
  const seen = [];
  for await (const sheet of owner) for await (const row of sheet) seen.push(row.getCell(1).value);
  assert.deepEqual(seen, [123]);
  const direct = new stream.xlsx.WorksheetReader({
    workbook: owner,
    id: 1,
    options: { worksheets: 'emit', styles: 'cache' },
    iterator: Readable.from([unzipSync(bytes)['xl/worksheets/sheet1.xml']]),
  });
  for await (const row of direct) seen.push(row.getCell(1).value);
  assert.deepEqual(seen, [123, 123]);
  assert.equal(owner.styles, view);
  await owner.read(Readable.from([bytes]), { styles: 'cache' });
  assert.equal(owner.styles.getStyleModel(1).numFmt, '0.00000');
  assert.equal(owner.styles.getDxfStyle(0).font.bold, true);
  assert.equal(view.getStyleModel(1).numFmt, 'mm-dd-yy');
});

test('cached registration leaves parsed records and the source archive intact', async () => {
  const bytes = await fixture();
  const owner = reader(bytes);
  await owner.read();
  const view = owner.styles;
  const original = view.xml;
  const first = view.getDxfStyle(0);
  const model = view.getStyleModel(1);
  assert.throws(() => view.addStyleModel({ numFmt: '0.000000' }), TypeError);
  assert.throws(() => view.addDxfStyle({ font: { size: -1 }, numFmt: '0.000000' }), RangeError);
  assert.equal(view.xml, original);
  const input = { font: { italic: true }, numFmt: '0.0000000' };
  assert.equal(view.addDxfStyle(input), 1);
  assert.equal(input.numFmtId, undefined);
  input.font.italic = false;
  const saved = view.getDxfStyle(1);
  assert.equal(saved.numFmtId, 165);
  assert.equal(saved.font.italic, true);
  assert.throws(() => {
    saved.font.italic = false;
  }, TypeError);
  assert.equal(view.getDxfStyle(1), saved);
  assert.equal(view.getDxfStyle(0), first);
  assert.equal(view.getStyleModel(1), model);
  const before = view.xml;
  view.render({
    writeXml(xml) {
      assert.equal(view.addDxfStyle({ numFmt: '0.0000000' }), 2);
      assert.equal(xml, before);
    },
  });
  assert.equal(view.getDxfStyle(2).numFmtId, 165);
  assert.match(view.xml, /<numFmts count="2">/);
  assert.match(view.xml, /<dxfs count="3">/);
  assert.equal(view.toXml(null), view.xml);
  assert.equal(view.getDxfStyle('1'), undefined);
  await owner.read(Readable.from([bytes]));
  assert.equal(owner.styles.xml, original);
  assert.equal(owner.styles.getDxfStyle(1), undefined);
  assert.equal(view.getDxfStyle(1), saved);
});

test('cached differential registration requires populated input tables only for the records it needs', async () => {
  for (const custom of [true, false]) {
    const owner = reader(await fixture({ dxf: false, custom }));
    await owner.read();
    const xml = owner.styles.xml;
    for (const style of [{}, { numFmt: '0.00' }, { numFmt: '0.0000000' }])
      assert.throws(() => owner.styles.addDxfStyle(style), TypeError);
    assert.equal(owner.styles.xml, xml);
  }
  const owner = reader(await fixture({ custom: false }));
  await owner.read();
  const xml = owner.styles.xml;
  assert.throws(() => owner.styles.addDxfStyle({ numFmt: '0.0000000' }), TypeError);
  assert.equal(owner.styles.xml, xml);
  assert.equal(owner.styles.addDxfStyle({ numFmt: '0.00' }), 1);
  assert.equal(owner.styles.getDxfStyle(1).numFmtId, 2);
  assert.equal(owner.styles.addDxfStyle({}), 2);
});

test('appending to validated XML preserves namespace bindings, sparse IDs and unrelated markup', async () => {
  const files = unzipSync(await fixture());
  const fake = '<!-- 😸 </dxfs> -->\r\n<![CDATA[</numFmts>]]>';
  const original = strFromU8(files[path])
    .replaceAll('numFmtId="164"', 'numFmtId="165"')
    .replace('<numFmts count="1">', fake + '<numFmts>')
    .replace('<dxfs count="1">', `<s:dxfs xmlns:s="${ns}" note='a count="7" >' count = '99'>`)
    .replace('</dxf></dxfs>', '</dxf>' + fake + '</s:dxfs>');
  files[path] = strToU8(original);
  const owner = reader(zipSync(files));
  await owner.read();
  // The view holds the text an XML processor sees, with LF line endings.
  assert.equal(owner.styles.xml, original.replaceAll('\r\n', '\n'));
  assert.equal(owner.styles.addDxfStyle({ font: { italic: true }, numFmt: '0.000" & "' }), 1);
  const updated = owner.styles.xml;
  assert.equal(updated.split(fake.replace('\r\n', '\n')).length, 3);
  assert.match(updated, /<numFmts count="2">/);
  assert.ok(updated.includes(`note='a count="7" >'`));
  assert.ok(updated.includes('</s:dxfs>'));
  files[path] = strToU8(updated);
  const reloaded = reader(zipSync(files));
  await reloaded.read();
  assert.equal(reloaded.styles.getStyleModel(1).numFmt, '0.00000');
  assert.equal(reloaded.styles.getDxfStyle(0).font.bold, true);
  assert.equal(reloaded.styles.getDxfStyle(1).font.italic, true);
  const format = reloaded.styles.getDxfStyle(1).numFmt;
  assert.equal(format.formatCode, '0.000" & "');
  assert.notEqual(format.id, 165);
});
