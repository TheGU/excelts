import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import * as ExcelTS from '@thegu/excelts';
import { addValueExamples, values, errors } from './value-examples.mjs';
if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const libs = [ExcelJS, ExcelTS];
// ExcelJS reads no link from the location without a relationship that ExcelTS writes.
function check(lib, sheet, missingTooltip, unlinked) {
  for (const [ref, written, writtenKind] of values) {
    const lost = unlinked && written?.hyperlink?.startsWith('#');
    const value = lost ? written.text : written;
    const kind = lost ? 'String' : writtenKind;
    const cell = sheet.getCell(ref);
    const label = kind === 'Hyperlink' ? value.text : String(value ?? '');
    assert.equal(cell.type, lib.ValueType[kind], ref);
    assert.equal(cell.formulaType, undefined, ref);
    assert.equal(cell.effectiveType, cell.type, ref);
    assert.equal(cell.text, label, ref);
    assert.equal(cell.html, label, ref);
    assert.equal(cell.isHyperlink, kind === 'Hyperlink', ref);
    if (kind === 'Hyperlink') assert.equal(cell.hyperlink, value.hyperlink);
    const expected =
      missingTooltip && ref === 'A6' ? { text: value.text, hyperlink: value.hyperlink } : value;
    assert.deepEqual(cell.value, expected, ref);
  }
  for (const [index, error] of errors.entries()) {
    const cell = sheet.getCell('B' + (index + 1));
    assert.equal(cell.type, lib.ValueType.Error);
    assert.equal(cell.formulaType, undefined);
    assert.equal(cell.text, error);
    assert.deepEqual(cell.value, { error });
  }
}
for (const lib of libs) {
  assert.deepEqual(
    { ...lib.ErrorValue },
    {
      NotApplicable: '#N/A',
      Ref: '#REF!',
      Name: '#NAME?',
      DivZero: '#DIV/0!',
      Null: '#NULL!',
      Value: '#VALUE!',
      Num: '#NUM!',
    },
  );
  for (const streaming of [false, true]) {
    for (const useSharedStrings of [false, true]) {
      const options = { useStyles: true, useSharedStrings };
      const book = streaming ? new lib.stream.xlsx.WorkbookWriter(options) : new lib.Workbook();
      const sheet = addValueExamples(book);
      check(lib, sheet, false);
      if (streaming) await book.commit();
      const data = streaming ? book.stream.read() : await book.xlsx.writeBuffer(options);
      const xml = strFromU8(unzipSync(data)['xl/worksheets/sheet1.xml']);
      const savedErrors = [...xml.matchAll(/<c\b[^>]*\br="(B[1-7])"[^>]*>.*?<\/c>/g)];
      assert.equal(savedErrors.length, errors.length);
      for (const [index, error] of errors.entries()) {
        const [markup, address] = savedErrors[index];
        assert.equal(address, 'B' + (index + 1));
        assert.match(markup, /\bt="e"/);
        assert.ok(markup.includes('<v>' + error + '</v>'), markup);
      }
      const omitted = streaming && lib === ExcelJS;
      assert.equal(xml.includes('tooltip="www.mylink.com"'), !omitted);
      for (const reader of libs) {
        const copy = await new reader.Workbook().xlsx.load(data);
        const unlinked = lib === ExcelTS && reader === ExcelJS;
        check(reader, copy.getWorksheet('Values'), omitted || reader === ExcelJS, unlinked);
        assert.equal(copy.getWorksheet('Sheet2').getCell('A1').name, 'Item.Price');
      }
    }
  }
}
console.log(
  'Checked seven value examples, all error codes and named links in 16 workbook transfers',
);
