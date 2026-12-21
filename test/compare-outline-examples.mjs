import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as ExcelTS from 'excelts';
import { addOutlineExamples, formula } from './outline-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libraries = [ExcelJS, ExcelTS];
function check(
  sheet,
  { lostSettings = false, lostRow = false, loaded = false, streamHandle = false } = {},
) {
  const props = sheet.properties;
  assert.equal(props.outlineLevelCol, lostSettings ? 0 : 2);
  assert.equal(props.outlineLevelRow, lostSettings ? 0 : 1);
  assert.deepEqual(
    props.outlineProperties,
    lostSettings ? undefined : { summaryBelow: false, summaryRight: false },
  );
  assert.equal(sheet.getColumn(3).outlineLevel, 1);
  assert.equal(sheet.getColumn(3).collapsed, lostSettings);
  assert.equal(sheet.getRow(3).outlineLevel, lostRow ? 0 : 1);
  assert.equal(sheet.getRow(3).collapsed, !lostRow);
  if (streamHandle) {
    assert.equal(sheet.conditionalFormattings, undefined);
    return;
  }
  const group = sheet.conditionalFormattings[0];
  assert.equal(group.ref, 'A1:E7');
  const rule = group.rules[0];
  assert.equal(rule.type, 'expression');
  assert.deepEqual(rule.formulae, [formula]);
  assert.equal(rule.priority, loaded ? 1 : undefined);
  assert.deepEqual(rule.style.fill, {
    type: 'pattern',
    pattern: 'solid',
    bgColor: { argb: 'FF00FF00' },
  });
}

for (const writer of libraries) {
  for (const streaming of [false, true]) {
    const book = streaming
      ? new writer.stream.xlsx.WorkbookWriter({ useStyles: true })
      : new writer.Workbook();
    for (const name of ['Blank', 'Populated']) {
      const sheet = book.addWorksheet(name);
      assert.deepEqual(addOutlineExamples(sheet, name === 'Populated'), {
        initial: 1,
        before: true,
        after: false,
      });
      check(sheet, { streamHandle: streaming && writer === ExcelJS });
    }
    const mixed = book.addWorksheet('Mixed');
    const expression = (priority) => ({ type: 'expression', priority, formulae: ['TRUE'] });
    mixed.addConditionalFormatting({
      ref: 'B2',
      rules: [expression(), expression(), expression(7)],
    });
    mixed.getCell('B2').value = 1;
    if (streaming) await book.commit();
    const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    const lostSettings = writer === ExcelJS && streaming;
    assert.equal(xml.includes('<outlinePr '), !lostSettings);
    assert.equal(xml.includes('<row r="3"'), writer === ExcelTS);
    assert.ok(xml.includes('<formula>' + formula + '</formula>'));
    for (const reader of libraries) {
      const copy = await new reader.Workbook().xlsx.load(bytes);
      check(copy.getWorksheet('Blank'), {
        loaded: true,
        lostSettings,
        lostRow: writer === ExcelJS,
      });
      check(copy.getWorksheet('Populated'), { loaded: true, lostSettings });
      assert.equal(copy.getWorksheet('Populated').getCell('C3').value, 42);
      const rules = copy.getWorksheet('Mixed').conditionalFormattings[0].rules;
      assert.deepEqual(
        rules.map((rule) => rule.priority),
        writer === ExcelJS ? [7, 8, 7] : [8, 9, 7],
      );
    }
  }
}
console.log(
  'Checked the checkerboard and five outline blocks, grouped rows and mixed priorities across eight transfers',
);
