// Compare live streaming writer styles XML snapshots with their final ZIP parts.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const XmlStream = ref('exceljs/lib/utils/xml-stream');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const date = new Date('2024-01-02T03:04:05.000Z');
function snapshot(styles, stage) {
  const xml = styles.xml;
  const methodXml = styles.toXml();
  assert.equal(typeof xml, 'string', `${stage}: styles.xml is a string`);
  assert.equal(typeof methodXml, 'string', `${stage}: toXml() is a string`);
  assert.equal(styles.xml, xml, `${stage}: styles.xml is nonmutating`);
  assert.equal(styles.toXml(), methodXml, `${stage}: toXml() is nonmutating`);
  assert.equal(methodXml, xml, `${stage}: both accessors agree`);
  assert.equal(styles.toXml(null), xml);
  for (const args of [[], [null]]) {
    const sink = new XmlStream();
    assert.equal(styles.render(sink, ...args), undefined, `${stage}: render return`);
    assert.equal(sink.xml, xml, `${stage}: render XML`);
  }
  const opaque = new Proxy(Object.freeze({}), {
    get() {
      assert.fail(`${stage}: unexpected access to transform input`);
    },
  });
  assert.equal(styles.prepare(opaque, opaque), undefined, `${stage}: prepare return`);
  assert.equal(styles.reconcile(opaque, opaque), undefined, `${stage}: reconcile return`);
  assert.equal(styles.xml, xml, `${stage}: transform hooks leave XML unchanged`);
  return xml;
}

async function verify(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const initial = snapshot(book.styles, 'before registration');
  const cellStyle = { font: { bold: true }, numFmt: '0.00' };
  const id = book.styles.addStyleModel(cellStyle);
  const dxfId = book.styles.addDxfStyle({ font: { italic: true }, numFmt: '0.00000' });
  const registered = snapshot(book.styles, 'after styles registration');
  assert.notEqual(initial, registered);
  assert.match(registered, /<dxfs count="1">/);
  assert.match(registered, /formatCode="0.00000"/);
  assert.doesNotMatch(initial, /formatCode="0.00000"/);
  const sheet = book.addWorksheet('Styled');
  sheet.addRow([1.25, date]).commit();
  const withDate = snapshot(book.styles, 'after date row');
  assert.notEqual(withDate, registered);
  sheet.addRow([2.5]).getCell(1).style = cellStyle;
  sheet.getRow(2).commit();
  assert.equal(snapshot(book.styles, 'after repeating registered style'), withDate);
  sheet.commit();
  assert.equal(snapshot(book.styles, 'after worksheet commit'), withDate);
  assert.equal(id, 1);
  assert.equal(dxfId, 0);

  await book.commit();
  const data = book.stream.read();
  const zipXml = strFromU8(unzipSync(data)['xl/styles.xml']);
  const finalSnapshot = snapshot(book.styles, 'after workbook commit');
  assert.equal(finalSnapshot, zipXml);
  assert.equal(finalSnapshot, withDate);

  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(data);
    assert.equal(copy.getWorksheet('Styled').getCell('A1').value, 1.25);
    assert.equal(copy.getWorksheet('Styled').getCell('A1').style.font?.bold, undefined);
    assert.equal(copy.getWorksheet('Styled').getCell('A2').style.font.bold, true);
    assert.equal(copy.getWorksheet('Styled').getCell('A2').style.numFmt, '0.00');
    assert.equal(copy.getWorksheet('Styled').getCell('B1').value.toISOString(), date.toISOString());
    assert.equal(copy.getWorksheet('Styled').getCell('B1').style.numFmt, 'mm-dd-yy');
  }

  const disabled = new Writer.stream.xlsx.WorkbookWriter({ useStyles: false });
  const plain = snapshot(disabled.styles, 'disabled styles before registration');
  disabled.styles.addStyleModel({ font: { bold: true }, numFmt: '0.00' });
  assert.equal(snapshot(disabled.styles, 'disabled styles after registration'), plain);
  disabled.addWorksheet('Dates').addRow([date]).commit();
  const dateOnly = snapshot(disabled.styles, 'disabled styles after date row');
  assert.notEqual(dateOnly, plain);
  await disabled.commit();
  const disabledData = disabled.stream.read();
  const disabledZipXml = strFromU8(unzipSync(disabledData)['xl/styles.xml']);
  const disabledFinal = snapshot(disabled.styles, 'disabled styles after workbook commit');
  assert.equal(disabledFinal, disabledZipXml);
  assert.equal(disabledFinal, dateOnly);
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(disabledData);
    assert.equal(copy.getWorksheet('Dates').getCell('A1').value.toISOString(), date.toISOString());
    assert.equal(copy.getWorksheet('Dates').getCell('A1').style.numFmt, 'mm-dd-yy');
  }
}

for (const Writer of libraries) await verify(Writer, libraries);
console.log(
  `Verified live writer styles XML snapshots across ${2 * libraries.length ** 2} writer-reader transfers`,
);
