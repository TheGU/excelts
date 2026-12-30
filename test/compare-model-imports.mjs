// ExcelJS models can change shape during writing and again on reload.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS from '@thegu/excelts';
import { png } from './image-examples.mjs';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');

const scenarios = {
  formatted: (w, s) => {
    s.columns = [
      { header: 'Order', width: 15, key: 'order' },
      { header: 'Date', key: 'date', style: { numFmt: 'yyyy-mm-dd' } },
    ];
    s.addRow(['Pen', new Date('2022-01-01')]);
    s.getCell('A1').font = { bold: true };
  },
  merge: (w, s) => {
    s.getCell('A1').value = 'Title';
    s.mergeCells('A1:C3');
  },
  note: (w, s) => {
    s.getCell('A1').value = 1;
    s.getCell('A1').note = 'note';
  },
  link: (w, s) => {
    s.getCell('A1').value = { hyperlink: 'https://example.test', text: 'More', tooltip: 'tooltip' };
  },
  rich: (w, s) => {
    s.getCell('A1').value = { richText: [{ font: { bold: true }, text: 'word' }] };
  },
  table: (w, s) => {
    s.addTable({
      ref: 'A1',
      name: 'Orders',
      columns: [{ name: 'Item' }, { name: 'Qty' }],
      rows: [
        ['Pen', 5],
        ['Box', 3],
      ],
    });
  },
  picture: (w, s) => {
    s.addImage(w.addImage({ buffer: png, extension: 'png' }), 'B2:C4');
  },
  rule: (w, s) => {
    s.addConditionalFormatting({
      ref: 'A1',
      rules: [{ type: 'expression', formulae: ['A1>0'], style: { font: { bold: true } } }],
    });
  },
  validation: (w, s) => {
    s.getCell('B2').dataValidation = { type: 'list', formulae: ['"Small,Large"'] };
  },
  names: (w, s) => {
    s.getCell('A1').name = 'OrderValue';
    s.getCell('A1').value = 5;
  },
  frozen: (w, s) => {
    s.views = [{ state: 'frozen', xSplit: 2, ySplit: 1 }];
  },
  filter: (w, s) => {
    s.autoFilter = 'A1:B5';
  },
  formula: (w, s) => {
    s.fillFormula('B2:B4', 'A2+1', [2, 3, 4]);
  },
  page: (w, s) => {
    s.pageSetup.printTitlesRow = '1:2';
    s.pageSetup.printArea = 'A1:C10';
    s.getRow(4).addPageBreak();
  },
};

const verify = {
  formatted: (s) => {
    assert.equal(s.getCell('A1').font.bold, true);
    assert.deepEqual(s.getCell('B2').value, new Date('2022-01-01'));
    assert.equal(s.getCell('B2').numFmt, 'yyyy-mm-dd');
  },
  merge: (s) => assert.equal(s.getCell('C3').master.address, 'A1'),
  note: (s) => assert.equal(s.getCell('A1').note, 'note'),
  link: (s) =>
    assert.deepEqual(s.getCell('A1').value, { text: 'More', hyperlink: 'https://example.test' }),
  rich: (s) =>
    assert.deepEqual(s.getCell('A1').value, { richText: [{ font: { bold: true }, text: 'word' }] }),
  table: (s) => {
    assert.equal(s.getTables()[0].name, 'Orders');
    assert.equal(s.getCell('B3').value, 3);
  },
  picture: (s) => {
    const { tl, br } = s.getImages()[0].range;
    assert.deepEqual([tl.nativeCol, tl.nativeRow, br.nativeCol, br.nativeRow], [1, 1, 3, 4]);
  },
  rule: (s) => {
    const [group] = s.conditionalFormattings;
    assert.equal(group.ref, 'A1');
    assert.deepEqual(group.rules[0].formulae, ['A1>0']);
    assert.equal(group.rules[0].style.font.bold, true);
  },
  validation: (s) => assert.deepEqual(s.getCell('B2').dataValidation.formulae, ['"Small,Large"']),
  names: (s) => assert.equal(s.getCell('A1').name, 'OrderValue'),
  frozen: (s) => {
    const [pane] = s.views;
    assert.deepEqual([pane.state, pane.xSplit, pane.ySplit], ['frozen', 2, 1]);
  },
  filter: (s) => assert.equal(s.autoFilter, 'A1:B5'),
  formula: (s) => {
    assert.equal(s.getCell('B4').formula, 'A4+1');
    assert.equal(s.getCell('B4').result, 4);
  },
  page: (s) => {
    assert.equal(s.pageSetup.printTitlesRow, '1:2');
    assert.equal(s.pageSetup.printArea, 'A1:C10');
  },
};

let transfers = 0;
for (const [key, setup] of Object.entries(scenarios)) {
  const original = new ExcelJS.Workbook();
  setup(original, original.addWorksheet('Data'));
  const fresh = structuredClone(original.model);
  const bytes = await original.xlsx.writeBuffer();
  const written = structuredClone(original.model);
  const loaded = await new ExcelJS.Workbook().xlsx.load(bytes);
  const reloaded = loaded.model;
  for (const model of [fresh, written, reloaded]) {
    const target = new ExcelTS.Workbook();
    target.model = model;
    if (key === 'page') {
      // The ExcelJS reader drops breaks from loaded models.
      assert.deepEqual(
        target.getWorksheet('Data').rowBreaks,
        model === reloaded ? [] : [{ id: 4, min: 0, max: 16383, man: 1 }],
      );
    }
    const out = await new ExcelJS.Workbook().xlsx.load(await target.xlsx.writeBuffer());
    verify[key](out.getWorksheet('Data'));
    transfers++;
  }
}
console.log(
  `Verified ${transfers} fresh, written and loaded ExcelJS models through ExcelTS export and ExcelJS readback`,
);
