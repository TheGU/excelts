// Live alignment, protection, border and fill behavior against ExcelJS 4.4.0.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!referenceOnly) libraries.push(await import('@thegu/excelts'));

const styles = {
  alignment: {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: true,
    indent: 2,
  },
  protection: { locked: false, hidden: true },
  border: {
    top: { style: 'thin', color: { argb: 'FF112233' } },
    bottom: { style: 'double', color: { argb: 'FF445566' } },
  },
  fill: {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFABCDEF' },
  },
};

// Use different edits before and after replacement so stale references are visible.
const edits = {
  alignment: [(a) => (a.horizontal = 'right'), (a) => (a.indent = 3)],
  protection: [(p) => (p.locked = true), (p) => (p.hidden = false)],
  border: [(b) => (b.top.color.argb = 'FF778899'), (b) => (b.top.style = 'medium')],
  fill: [(f) => (f.fgColor.argb = 'FF998877'), (f) => (f.fgColor.argb = 'FF010203')],
};

async function exercise(Writer, Readers) {
  const book = new Writer.Workbook();
  const expected = [];
  for (const [field, initial] of Object.entries(styles)) {
    const [edit, replace] = edits[field];
    const sheet = book.addWorksheet(field);
    for (const ref of ['A1', 'A2', 'A4', 'F1', 'A10']) sheet.getCell(ref).value = ref;
    const direct = sheet.getCell('A1'),
      viaStyle = sheet.getCell('A2');
    const shared = structuredClone(initial);
    direct[field] = shared;
    viaStyle.style[field] = shared;
    assert.equal(direct[field], shared);
    assert.equal(viaStyle[field], shared);
    edit(shared);

    const replacement = structuredClone(initial);
    direct[field] = replacement;
    replace(replacement);
    assert.equal(direct[field], replacement);
    assert.equal(viaStyle[field], shared);

    const rowValue = structuredClone(initial),
      columnValue = structuredClone(initial);
    sheet.getRow(4)[field] = rowValue;
    sheet.getColumn(6)[field] = columnValue;
    sheet.getCell('H4').value = 'later';
    sheet.getCell('F9').value = 'later';
    edit(rowValue);
    replace(columnValue);
    sheet.mergeCells('A10:B10');
    const merged = structuredClone(initial);
    sheet.getCell('A10')[field] = merged;
    edit(merged);
    for (const [address, value] of Object.entries({
      A1: replacement,
      A2: shared,
      A4: rowValue,
      H4: rowValue,
      F1: columnValue,
      F9: columnValue,
      A10: merged,
      B10: merged,
    })) {
      assert.equal(sheet.getCell(address)[field], value, field + ' ' + address);
      expected.push([field, address, structuredClone(value)]);
    }
  }
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    for (const [field, address, value] of expected)
      assert.deepEqual(
        copy.getWorksheet(field).getCell(address)[field],
        value,
        field + ' ' + address,
      );
  }
}

async function exerciseStreaming(Writer, Readers) {
  const book = new Writer.stream.xlsx.WorkbookWriter({ useStyles: true });
  const sheet = book.addWorksheet('Styles');
  const expected = [];
  for (const [field, initial] of Object.entries(styles)) {
    const row = sheet.addRow([field]);
    const value = structuredClone(initial);
    row.getCell(1)[field] = value;
    const [edit] = edits[field];
    edit(value);
    expected.push([row.number, field, structuredClone(value)]);
    row.commit();
    Object.assign(value, structuredClone(initial));
  }
  await book.commit();
  const bytes = book.stream.read();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    for (const [number, field, value] of expected)
      assert.deepEqual(
        copy.getWorksheet('Styles').getCell(number, 1)[field],
        value,
        field + ' after row commit',
      );
  }
}
async function editGradient(Writer, Readers) {
  const book = new Writer.Workbook();
  const cell = book.addWorksheet('Gradient').getCell('A1');
  cell.value = 'Stops';
  const stops = [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { argb: 'FF445566' } },
  ];
  cell.fill = { type: 'gradient', gradient: 'angle', degree: 90, stops };
  assert.equal(cell.fill.stops, stops);
  cell.fill.stops.splice(1, 0, { position: 0.5, color: { argb: 'FF556677' } });
  stops[1].color.argb = 'FF123456';
  cell.fill.degree = 135;
  const bytes = await book.xlsx.writeBuffer();
  for (const Reader of Readers) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const fill = copy.getWorksheet('Gradient').getCell('A1').fill;
    assert.deepEqual(fill, { type: 'gradient', gradient: 'angle', degree: 135, stops });
    const inserted = { position: 0.75, color: { argb: 'FF998877' } };
    fill.stops.splice(2, 0, inserted);
    const next = await copy.xlsx.writeBuffer();
    for (const SecondReader of Readers) {
      const saved = await new SecondReader.Workbook().xlsx.load(next);
      assert.deepEqual(saved.getWorksheet('Gradient').getCell('A1').fill.stops, [
        stops[0],
        stops[1],
        inserted,
        stops[2],
      ]);
    }
  }
}

for (const Writer of libraries) {
  await editGradient(Writer, libraries);
  await exercise(Writer, libraries);
  await exerciseStreaming(Writer, libraries);
}
console.log(
  `Verified live styles with ${libraries.length ** 2 * 3} transfers. Gradient second saves passed in all ${libraries.length ** 3} cases.`,
);
