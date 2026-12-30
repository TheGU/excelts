// Compare streaming style registration and reader style lookup with ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const date = new Date('2024-01-02T03:04:05.000Z');
const snapshot = (value) => JSON.parse(JSON.stringify(value));

async function makeData(Writer) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const styles = book.styles;
  const style = { font: { bold: true }, numFmt: '0.00' };
  const formattedId = styles.addStyleModel(style);
  assert.equal(styles.addStyleModel(style), formattedId, 'matching cell styles reuse an ID');
  assert.equal(styles.addStyleModel(structuredClone(style)), formattedId);
  const dxfId = styles.addDxfStyle({ font: { bold: true }, numFmt: '0.00000' });
  assert.equal(styles.getDxfStyle(dxfId).numFmtId, 164);
  assert.equal(styles.addDxfStyle({ font: { bold: true }, numFmt: '0.00000' }), dxfId + 1);
  assert.equal(styles.getDxfStyle(dxfId).font.bold, true);
  const styled = book.addWorksheet('Transfer');
  styled.addRow([1.25, date]).getCell(1).style = style;
  styled.getRow(1).commit();
  await book.commit();
  return { data: book.stream.read(), formattedId, dxfId };
}

async function disabledData(Writer) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: false });
  const dateStyleId = book.styles.dateStyleId;
  assert.equal(dateStyleId, 1);
  assert.equal(book.styles.addStyleModel({}, Writer.ValueType.Date), dateStyleId);
  assert.deepEqual(book.styles.getStyleModel(dateStyleId), {});
  const id = book.styles.addStyleModel({ font: { bold: true }, numFmt: '0.00' });
  assert.equal(id, 0);
  const sheet = book.addWorksheet('Disabled');
  sheet.addRow([date]).commit();
  await book.commit();
  return { data: book.stream.read(), dateStyleId };
}

async function read(lib, data, mode, writer) {
  const reader = new lib.stream.xlsx.WorkbookReader(Readable.from([data]), {
    styles: mode,
    sharedStrings: 'cache',
  });
  const initial = reader.styles;
  const rows = [];
  for await (const sheet of reader) {
    for await (const row of sheet) {
      rows.push({
        name: sheet.name,
        values: row.values,
        first: snapshot(row.getCell(1).style),
        second: snapshot(row.getCell(2).style),
      });
    }
  }
  const name = (lib) => (lib === ExcelJS ? 'ExcelJS' : 'ExcelTS');
  assert.equal(
    initial === reader.styles,
    mode === 'ignore',
    `${name(writer)} to ${name(lib)} with styles=${mode}, ${data.length} bytes and ${rows.length} rows`,
  );
  assert.equal(reader.styles.getStyleModel(9999), null);
  const lookup = reader.styles.getStyleModel(1);
  const dxf =
    mode === 'cache' && rows[0].name === 'Transfer' ? reader.styles.getDxfStyle(0) : undefined;
  return { rows, lookup, dxf };
}

async function verify(Writer, Readers) {
  const enabled = await makeData(Writer);
  const disabled = await disabledData(Writer);
  assert.equal(enabled.formattedId, 1);
  assert.equal(enabled.dxfId, 0);
  for (const Reader of Readers) {
    const cached = await read(Reader, enabled.data, 'cache', Writer);
    assert.equal(cached.rows.length, 1);
    const transferred = cached.rows.find((row) => row.name === 'Transfer');
    assert.equal(transferred.values[1], 1.25);
    assert.equal(transferred.values[2].toISOString(), date.toISOString());
    assert.equal(transferred.first.font.bold, true);
    assert.equal(transferred.first.numFmt, '0.00');
    assert.equal(transferred.second.numFmt, 'mm-dd-yy');
    assert.equal(cached.lookup.font.bold, true);
    assert.equal(cached.lookup.numFmt, '0.00');
    assert.equal(cached.dxf.font.bold, true);
    assert.equal(cached.dxf.numFmt.id, 164);
    assert.equal(cached.dxf.numFmt.formatCode, '0.00000');
    const ignored = await read(Reader, enabled.data, 'ignore', Writer);
    assert.equal(ignored.rows.length, 1);
    assert.equal(typeof ignored.rows.find((row) => row.name === 'Transfer').values[2], 'number');
    assert.equal(ignored.lookup, null);

    const disabledRead = await read(Reader, disabled.data, 'cache', Writer);
    assert.equal(disabledRead.rows[0].values[1].toISOString(), date.toISOString());
    assert.equal(disabledRead.lookup.numFmt, 'mm-dd-yy');
  }
}

for (const Writer of libraries) await verify(Writer, libraries);
console.log(
  `Verified streaming style registrations, dates and cache/ignore readers across ${3 * libraries.length ** 2} transfers`,
);
