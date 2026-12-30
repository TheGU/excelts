// Exercise all fields whose strict reads still fail after allowing undefined.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { Readable } from 'node:stream';
import { nullReads, presentReads } from './scalar-reads.mjs';
import { unzipSync, strFromU8 } from 'fflate';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS];
if (!process.argv.includes('--reference')) libraries.push((await import('@thegu/excelts')).default);
const extras = ['notEqual', 'notBetween', 'lessThanOrEqual', 'greaterThanOrEqual'];
const formula = '$C$1+1';

function checkGrid(sheet, reader) {
  const cell = sheet.getCell('B3');
  assert.deepEqual(cell.dataValidation, { type: 'any', prompt: 'No constraint' });
  assert.equal(cell.row, 3);
  assert.equal(cell.col, 2);
  assert.deepEqual(cell.fullAddress, { sheetName: 'Records', address: 'B3', row: 3, col: 2 });
  assert.deepEqual(sheet.getRow(3).dimensions, { min: 2, max: 2 });
  assert.equal(sheet.getTable('NoTheme').model.style.theme, null);
  if (reader) assert.deepEqual(sheet.headerFooter, reader === ExcelJS ? null : {});
  else
    for (const key of [
      'oddHeader',
      'oddFooter',
      'evenHeader',
      'evenFooter',
      'firstHeader',
      'firstFooter',
    ])
      assert.equal(sheet.headerFooter[key], null);
  const rules = sheet.conditionalFormattings[0].rules;
  assert.deepEqual(
    rules.slice(1).map((rule) => rule.operator),
    extras,
  );
  return rules[0].cfvo[0].value;
}

for (const Writer of libraries) {
  const csv = await new Writer.Workbook().csv.read(
    Readable.from([Buffer.from('"left\tright"\r\n')]),
    { parserOptions: { delimiter: '\t', quote: false } },
  );
  assert.deepEqual(csv.getRow(1).values.slice(1), ['"left', 'right"']);
  const book = new Writer.Workbook();
  const sheet = book.addWorksheet('Records');
  sheet.addTable({
    name: 'NoTheme',
    ref: 'A1',
    columns: [{ name: 'Label' }],
    rows: [[1]],
    style: { theme: null },
  });
  sheet.getCell('B3').value = 2;
  sheet.getCell('A4').value = { text: 12.5, hyperlink: 'https://example.test/' };
  assert.equal(sheet.getCell('A4').model.text, 12.5);
  sheet.getCell('B3').dataValidation = { type: 'any', prompt: 'No constraint' };
  sheet.addConditionalFormatting({
    ref: 'B3',
    rules: [
      {
        type: 'colorScale',
        cfvo: [{ type: 'formula', value: formula }, { type: 'max' }],
        color: [{ argb: 'FF000000' }, { argb: 'FFFFFFFF' }],
      },
      ...extras.map((operator) => ({
        type: 'cellIs',
        operator,
        formulae: operator === 'notBetween' ? [1, 10] : [1],
      })),
    ],
  });
  sheet.addConditionalFormatting({
    ref: 'C3',
    rules: [
      {
        type: 'iconSet',
        iconSet: '3TrafficLights',
        cfvo: [0, 33, 67].map((value) => ({ type: 'percent', value })),
      },
    ],
  });
  assert.equal(sheet.conditionalFormattings[1].rules[0].iconSet, '3TrafficLights');
  assert.equal(checkGrid(sheet), formula);
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.match(xml, /<cfvo type="formula" val="\$C\$1\+1"\/>/);
  for (const Reader of libraries) {
    const copy = await new Reader.Workbook().xlsx.load(bytes);
    const value = checkGrid(copy.getWorksheet('Records'), Reader);
    assert.equal(
      copy.getWorksheet('Records').getCell('A4').model.text,
      Writer === ExcelJS ? '12.5' : 12.5,
    );
    assert.equal(
      copy.getWorksheet('Records').conditionalFormattings[1].rules[0].iconSet,
      Writer === ExcelJS && Reader === ExcelJS ? '3TrafficLights' : '3TrafficLights1',
    );
    if (Reader === ExcelJS) assert.ok(Number.isNaN(value));
    else {
      assert.equal(value, formula);
      const second = unzipSync(await copy.xlsx.writeBuffer());
      assert.match(
        strFromU8(second['xl/worksheets/sheet1.xml']),
        /<cfvo type="formula" val="\$C\$1\+1"\/>/,
      );
    }
  }
}
// ExcelJS has no model for these rules, so only ExcelTS can write them.
if (libraries.length > 1) {
  const book = new libraries[1].Workbook();
  book.addWorksheet('Records').addConditionalFormatting({
    ref: 'A1:A3',
    rules: [
      { type: 'duplicateValues' },
      { type: 'containsText', operator: 'beginsWith', text: 'a' },
    ],
  });
  const copy = await new libraries[1].Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(
    copy
      .getWorksheet('Records')
      .conditionalFormattings[0].rules.map((rule) => [rule.type, rule.operator]),
    [
      ['duplicateValues', undefined],
      ['containsText', 'beginsWith'],
    ],
  );
}
console.log(
  `Checked ${nullReads.length + presentReads.length} scalar read differences with CSV parsing and ${libraries.length ** 2} workbook ${libraries.length === 1 ? 'transfer' : 'transfers'}`,
);
