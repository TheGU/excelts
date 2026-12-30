#!/usr/bin/env node
// Compare shared table appearance and column styles across model transfers.
// Usage: node test/compare-model-table-styles.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

function setup(Library, separate = false) {
  const book = new Library.Workbook();
  const style = { theme: 'TableStyleMedium2', showRowStripes: true };
  const font = { bold: true, color: { argb: 'FF102030' } };
  const columnStyle = { font };
  const sheets = ['One', 'Two'].map((name) => book.addWorksheet(name));
  const tables = sheets.map((sheet, index) => {
    const table = sheet.addTable({
      name: `Items${index ? 'Two' : 'One'}`,
      ref: 'A1',
      columns: [
        { name: 'Item', style: separate ? structuredClone(columnStyle) : columnStyle },
        { name: 'Qty', style: separate ? structuredClone(columnStyle) : columnStyle },
      ],
      rows: [
        ['Pen', 1],
        ['Box', 2],
      ],
      style: separate ? structuredClone(style) : style,
    });
    table.commit();
    sheet.getCell('D1').font = separate ? structuredClone(font) : font;
    return table;
  });
  return { book, tables };
}

function checkLinks(book, shared, label) {
  const [one, two] = book.worksheets;
  const [first, second] = [one, two].map((sheet) =>
    sheet.getTable(sheet.name === 'One' ? 'ItemsOne' : 'ItemsTwo'),
  );
  assert.equal(first.model.style === second.model.style, shared, `${label}: table style`);
  const firstStyle = first.getColumn(0).style;
  const secondStyle = second.getColumn(0).style;
  assert.equal(firstStyle === secondStyle, shared, `${label}: column style`);
  assert.equal(firstStyle.font, one.getCell('A1').font, `${label}: header font`);
  assert.equal(firstStyle.font, one.getCell('A2').font, `${label}: data font`);
  assert.equal(firstStyle.font === one.getCell('D1').font, shared, `${label}: outside font`);
  assert.equal(
    firstStyle.font === second.getColumn(1).style.font,
    shared,
    `${label}: second column font`,
  );
}

function edit(book) {
  const first = book.worksheets[0].getTable('ItemsOne');
  first.getColumn(0).style.font.color.argb = 'FF778899';
  first.model.style.showRowStripes = false;
}

function values(book) {
  return book.worksheets.flatMap((sheet) => {
    const table = sheet.getTable(sheet.name === 'One' ? 'ItemsOne' : 'ItemsTwo');
    return [
      table.model.style.showRowStripes,
      table.getColumn(0).style?.font?.color?.argb,
      sheet.getCell('A1').font?.color?.argb,
      sheet.getCell('A2').font?.color?.argb,
      sheet.getCell('D1').font?.color?.argb,
    ];
  });
}

const original = [true, 'FF102030', 'FF102030', 'FF102030', 'FF102030'];
const expected = (separate) =>
  separate
    ? [false, 'FF778899', 'FF778899', 'FF778899', 'FF102030', ...original]
    : [
        false,
        'FF778899',
        'FF778899',
        'FF778899',
        'FF778899',
        ...[false, 'FF778899', 'FF778899', 'FF778899', 'FF778899'],
      ];

// ExcelJS reads only its own dxfId. It ignores the standard dataDxfId
// on ExcelTS output, then drops the column format on its next save.
// Cell colors and stripes must survive every route.
function savedValues(separate, hasFormat) {
  const result = expected(separate);
  if (!hasFormat) result[1] = result[6] = undefined;
  return result;
}

// A style obtained from a cell can itself become a column patch.
function checkCellStyle(Library) {
  const source = new Library.Workbook();
  const sheet = source.addWorksheet('CellStyle');
  const outside = sheet.getCell('F5');
  outside.value = 'Outside';
  outside.font = { bold: true };
  sheet.addTable({
    name: 'Items',
    ref: 'A1',
    columns: [{ name: 'Item', style: outside.style }],
    rows: [['Pen']],
  });
  const copy = new Library.Workbook();
  copy.model = structuredClone(source.model);
  const restored = copy.getWorksheet('CellStyle');
  const column = restored.getTable('Items').getColumn(0);
  assert.equal(column.style, restored.getCell('F5').style);
  column.style.numFmt = '0%';
  assert.equal(restored.getCell('F5').numFmt, '0%');
  assert.equal(outside.numFmt, undefined);
}

let transfers = 0;
let pairs = 0;
for (const [name, Library] of libraries) {
  checkCellStyle(Library);
  transfers++;
  for (const separate of [false, true]) {
    const { book: source } = setup(Library, separate);
    checkLinks(source, !separate, `${name} live${separate ? ' separate' : ''}`);
    const copy = new Library.Workbook();
    copy.model = structuredClone(source.model);
    checkLinks(copy, !separate, `${name} restored${separate ? ' separate' : ''}`);
    edit(copy);
    assert.deepEqual(values(source), [...original, ...original], `${name}: source unchanged`);
    assert.deepEqual(values(copy), expected(separate), `${name}: edited values`);
    const bytes = await copy.xlsx.writeBuffer();
    for (const [readerName, Reader] of libraries) {
      const label = `${name}${separate ? ' separate' : ''} -> ${readerName}`;
      const loaded = await new Reader.Workbook().xlsx.load(bytes);
      const hasFormat = Library === ExcelJS || Reader !== ExcelJS;
      assert.deepEqual(values(loaded), savedValues(separate, hasFormat), label);
      const bytesAgain = await loaded.xlsx.writeBuffer();
      const second = await new Library.Workbook().xlsx.load(bytesAgain);
      const roundTrip = hasFormat && (Reader === ExcelJS || Library !== ExcelJS);
      assert.deepEqual(values(second), savedValues(separate, roundTrip), `${label} second save`);
      if (Reader === ExcelTS && Library === ExcelJS) {
        const standard = await new ExcelTS.Workbook().xlsx.load(bytesAgain);
        assert.deepEqual(values(standard), expected(separate), `${label} standard column format`);
      }
      pairs++;
    }
    transfers++;
  }
}
console.log(
  `Verified ${transfers} table-style model transfers, ${pairs} XLSX reader/writer pairs and ${pairs} second saves.`,
);
