import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream, ValueType } from '@thegu/excelts';

const readerFor = (bytes, styles) =>
  new stream.xlsx.WorkbookReader(Readable.from([bytes]), { styles });
test('writer style registration shares row IDs and exposes stable snapshots through commit', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const styles = writer.styles;
  assert.equal(styles.getStyleModel(90), null);
  const style = { numFmt: '0.00', font: { bold: true } };
  const id = styles.addStyleModel(style, ValueType.Number);
  assert.equal(id, 1);
  assert.equal(styles.addStyleModel(structuredClone(style)), id);
  style.font.bold = false;
  const snapshot = styles.getStyleModel(id);
  assert.equal(snapshot.font.bold, true);
  assert.throws(() => {
    snapshot.font.bold = false;
  }, TypeError);
  assert.equal(styles.getStyleModel(id), snapshot);
  assert.throws(() => styles.addStyleModel({ font: { size: -1 } }), RangeError);
  const sheet = writer.addWorksheet();
  const row = sheet.addRow([12, new Date('2025-03-16')]);
  row.getCell(1).style = { numFmt: '0.00', font: { bold: true } };
  row.commit();
  assert.equal(styles.getStyleModel(2).numFmt, 'mm-dd-yy');
  await writer.commit();
  assert.equal(writer.styles, styles);
  assert.throws(() => styles.addStyleModel({ font: { italic: true } }), /finalized/);
  const bytes = writer.stream.read();
  const files = unzipSync(bytes);
  assert.match(strFromU8(files['xl/styles.xml']), /<cellXfs count="3">/);
  assert.match(strFromU8(files['xl/worksheets/sheet1.xml']), /<c r="A1" s="1"/);
  const reader = readerFor(bytes, 'cache');
  const before = reader.styles;
  assert.equal(before.getStyleModel(1), null);
  await reader.read();
  const cached = reader.styles;
  assert.notEqual(cached, before);
  assert.equal(cached.getStyleModel(1).font.bold, true);
  assert.equal(cached.getStyleModel(1).numFmt, '0.00');
  assert.equal(cached.getStyleModel(1), cached.getStyleModel(1));
  assert.equal(cached.getStyleModel(2).numFmt, 'mm-dd-yy');
  assert.equal(cached.getStyleModel(0).font.name, 'Calibri');
  assert.deepEqual(cached.getStyleModel(0).fill, { type: 'pattern', pattern: 'none' });
  assert.deepEqual(cached.getStyleModel(0).border, {});
  assert.equal(cached.getStyleModel(900), null);
  assert.equal(cached.getStyleModel('constructor'), null);
  assert.throws(() => {
    cached.getStyleModel(1).font.bold = false;
  }, TypeError);
  await reader.read(Readable.from([bytes]), { styles: 'ignore' });
  assert.equal(reader.styles.getStyleModel(1), null);
  assert.equal(cached.getStyleModel(1).font.bold, true);
});

test('explicit differential registrations append records and preserve number format IDs in both views', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const styles = writer.styles;
  const format = { font: { italic: true }, numFmt: '0.00000' };
  assert.equal(styles.addDxfStyle(format), 0);
  assert.equal(styles.addDxfStyle(format), 1);
  assert.equal(styles.getDxfStyle(0).numFmtId, 164);
  assert.equal(styles.getDxfStyle(1).font.italic, true);
  assert.equal(styles.getDxfStyle(2), undefined);
  assert.equal(format.numFmtId, undefined);
  const sheet = writer.addWorksheet();
  sheet.addRow([12]);
  sheet.addConditionalFormatting({
    ref: 'A1',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } }],
  });
  await writer.commit();
  assert.throws(() => styles.addDxfStyle({}), /finalized/);
  const bytes = writer.stream.read();
  const xml = strFromU8(unzipSync(bytes)['xl/styles.xml']);
  assert.match(xml, /<dxfs count="3">/);
  const copy = await new Workbook().xlsx.load(bytes);
  assert.equal(copy.getWorksheet().conditionalFormattings[0].rules[0].style.font.bold, true);
  const reader = readerFor(bytes, 'cache');
  await reader.read();
  const dxf = reader.styles.getDxfStyle(0);
  assert.equal(dxf.font.italic, true);
  assert.deepEqual(dxf.numFmt, { id: 164, formatCode: '0.00000' });
  assert.equal(dxf.alignment, null);
  assert.equal(reader.styles.getDxfStyle(2).font.bold, true);
  assert.equal(reader.styles.getDxfStyle(3), undefined);
});

test('disabled streaming styles keep date registration and ignore other cell formats', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const styles = writer.styles;
  assert.equal(styles.addStyleModel({ font: { bold: true } }), 0);
  assert.equal(styles.dateStyleId, 1);
  assert.equal(styles.addStyleModel({}, ValueType.Date), 1);
  assert.deepEqual(styles.getStyleModel(1), {});
  assert.throws(() => styles.addDxfStyle({}), TypeError);
  writer
    .addWorksheet()
    .addRow([new Date('2025-01-03')])
    .commit();
  await writer.commit();
  assert.equal(styles.dateStyleId, 1);
  const bytes = writer.stream.read();
  const ignored = readerFor(bytes, 'ignore');
  const before = ignored.styles;
  await ignored.read();
  assert.equal(ignored.styles, before);
  assert.equal(ignored.styles.getStyleModel(1), null);
  const cached = readerFor(bytes, 'cache');
  await cached.read();
  assert.equal(cached.styles.getStyleModel(1).numFmt, 'mm-dd-yy');
});

test('whole styles capture each committed row and leave streaming reader caches isolated', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = writer.addWorksheet();
  const input = { font: { size: 10 } };
  for (const n of [12, 14, 14]) {
    const row = sheet.addRow([n]);
    row.getCell(1).style = input;
    input.font.size = n;
    row.commit();
  }
  input.font.size = 16;
  await writer.commit();
  const reader = readerFor(writer.stream.read(), 'cache');
  const sizes = [];
  for await (const tab of reader)
    for await (const row of tab) {
      const cell = row.getCell(1);
      sizes.push(cell.font.size);
      cell.font.size = 20;
    }
  assert.deepEqual(sizes, [12, 14, 14]);
  assert.equal(reader.styles.getStyleModel(1).font.size, 12);
  assert.equal(reader.styles.getStyleModel(2).font.size, 14);
});

test('style XML previews follow row and conditional registrations without sealing the writer', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const styles = writer.styles;
  const initial = styles.xml;
  assert.match(initial, /<styleSheet /);
  assert.equal(initial, styles.toXml());
  assert.equal(initial, styles.toXml(null));
  assert.throws(() => {
    styles.xml = '';
  }, TypeError);
  assert.throws(() => styles.toXml({ fonts: ['<broken/>'] }), TypeError);
  const sheet = writer.addWorksheet('Report');
  const row = sheet.addRow([1.25]);
  row.getCell(1).numFmt = '0.000" A&B"';
  assert.equal(styles.xml, initial);
  row.commit();
  const registered = styles.toXml();
  assert.match(registered, / A&amp;B/);
  assert.equal(styles.addStyleModel({ numFmt: '0.000" A&B"' }), 1);
  assert.equal(styles.xml, registered);
  assert.equal(styles.addDxfStyle({ font: { bold: true } }), 0);
  const differential = styles.xml;
  assert.match(differential, /<dxfs count="1">/);
  sheet.addConditionalFormatting({
    ref: 'A1',
    rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: { italic: true } } }],
  });
  sheet.commit();
  await writer.addStyles();
  const staged = styles.toXml();
  assert.match(staged, /<dxfs count="2">/);
  await writer.commit();
  const xml = strFromU8(unzipSync(writer.stream.read())['xl/styles.xml']);
  assert.equal(styles.xml, xml);
  assert.equal(staged, xml);
  assert.doesNotMatch(initial, / A&amp;B/);
  assert.doesNotMatch(registered, /<dxfs count="1">/);
});

test('disabled style previews leave the date ID available and independent across writers', async () => {
  const a = new stream.xlsx.WorkbookWriter();
  const b = new stream.xlsx.WorkbookWriter();
  const before = a.styles.xml;
  assert.equal(before, b.styles.toXml());
  assert.match(before, /<cellXfs count="1">/);
  a.addWorksheet()
    .addRow([new Date('2024-01-01')])
    .commit();
  assert.equal(a.styles.dateStyleId, 1);
  assert.match(a.styles.toXml(), /<cellXfs count="2">/);
  assert.equal(b.styles.xml, before);
  b.addWorksheet().addRow(['text']).commit();
  await Promise.all([a.commit(), b.commit()]);
  for (const writer of [a, b]) {
    assert.equal(writer.styles.xml, strFromU8(unzipSync(writer.stream.read())['xl/styles.xml']));
  }
});

test('style transform hooks ignore opaque inputs and render a stable snapshot to a receiver', async () => {
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  const { styles } = writer;
  const opaque = Object.freeze({
    get fonts() {
      assert.fail('Unexpected access');
    },
  });
  const initial = styles.xml;
  assert.equal(styles.prepare(opaque, opaque), undefined);
  assert.equal(styles.reconcile(opaque, opaque), undefined);
  assert.equal(styles.xml, initial);
  const sink = {
    snapshots: [],
    writeXml(xml) {
      this.snapshots.push(xml);
      styles.addStyleModel({ numFmt: '0.00000' });
      return this;
    },
  };
  assert.equal(styles.render(sink), undefined);
  assert.deepEqual(sink.snapshots, [initial]);
  assert.notEqual(styles.xml, initial);
  assert.equal(styles.render(sink, null), undefined);
  assert.deepEqual(sink.snapshots, [initial, styles.xml]);
  writer.addWorksheet('Data').addRow([2]).commit();
  await writer.commit();
  const saved = strFromU8(unzipSync(writer.stream.read())['xl/styles.xml']);
  const chunks = [];
  styles.render({ writeXml: (xml) => chunks.push(xml) });
  assert.deepEqual(chunks, [saved]);
});

test('invalid style sinks, external models and write failures do not finalize the writer', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const { styles } = writer;
  const initial = styles.xml;
  const failure = new Error('Rejected style part');
  let attempts = 0;
  const sink = {
    writeXml() {
      attempts++;
      throw failure;
    },
  };
  assert.throws(() => styles.render({}, null), TypeError);
  assert.throws(() => styles.render(sink, { fonts: ['<bad/>'] }), TypeError);
  assert.equal(attempts, 0);
  assert.throws(
    () => styles.render(sink),
    (error) => error === failure,
  );
  assert.equal(attempts, 1);
  assert.equal(styles.xml, initial);
  writer
    .addWorksheet()
    .addRow([new Date('2024-06-30')])
    .commit();
  await writer.commit();
  assert.notEqual(styles.xml, initial);
  assert.equal(styles.xml, strFromU8(unzipSync(writer.stream.read())['xl/styles.xml']));
});
