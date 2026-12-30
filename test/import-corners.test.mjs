import test from 'node:test';
import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

const path = 'xl/worksheets/sheet1.xml';
async function fixture(merges, areas) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('B3').value = 'Heading';
  sheet.getCell('C4').font = { italic: true };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const records =
    '<mergeCells>' +
    merges.map((ref) => `<mergeCell ref="${ref}"/>`).join('') +
    '</mergeCells>' +
    `<dataValidations><dataValidation sqref="${areas}" type="whole"><formula1>1</formula1><formula2>5</formula2></dataValidation></dataValidations>`;
  parts[path] = strToU8(
    strFromU8(parts[path]).replace('</worksheet>', () => records + '</worksheet>'),
  );
  return zipSync(parts);
}

function check(sheet) {
  assert.equal(sheet.getCell('C4').master, sheet.getCell('B3'));
  assert.equal(sheet.getCell('D6').value, 'Heading');
  assert.equal(sheet.getCell('C4').font.italic, true);
  assert.deepEqual(sheet.model.merges, ['B3:D6']);
  assert.deepEqual(sheet.dataValidations.find('F4').formulae, [1, 5]);
  assert.deepEqual(Object.keys(sheet.dataValidations.model), ['F3:H6', 'J2:J5']);
}

test('merge and validation imports normalize corners without replacing independent styles', async () => {
  const bytes = await fixture(['$D$6:$B$3'], 'F6:H3 J5:J2');
  const book = await new Workbook().xlsx.load(bytes);
  const sheet = book.getWorksheet();
  check(sheet);
  assert.equal(sheet.dataValidations.find('F4'), sheet.dataValidations.find('J5'));
  const model = book.model;
  const tab = model.worksheets[0];
  tab.merges = ['B6:D3'];
  const rule = tab.dataValidations['F3:H6'];
  tab.dataValidations = { 'H6:F3': rule, 'J5:J2': rule };
  const restored = new Workbook();
  restored.model = model;
  check(restored.getWorksheet());
  assert.equal(
    restored.getWorksheet().dataValidations.find('F4'),
    restored.getWorksheet().dataValidations.find('J5'),
  );
  const copy = await new Workbook().xlsx.load(await restored.xlsx.writeBuffer());
  check(copy.getWorksheet());
  const { merges, ...legacy } = tab;
  const target = new Workbook().addWorksheet('Imported');
  target.model = { ...legacy, mergeCells: merges };
  check(target);
  assert.throws(() => {
    target.model = { ...legacy, mergeCells: [...merges, 'E7:C4'] };
  }, /already merged/);
  check(target);
  const ignored = (
    await new Workbook().xlsx.load(bytes, { ignoreNodes: ['mergeCells', 'dataValidations'] })
  ).getWorksheet();
  assert.equal(ignored.hasMerges, false);
  assert.equal(ignored.getCell('C4').font.italic, true);
  assert.equal(ignored.dataValidations.find('J5'), undefined);
});

test('reordered corners respect worksheet limits, overlaps and failed load rollback', async () => {
  const book = new Workbook();
  const held = book.addWorksheet('Before');
  const bytes = await fixture(['D6:B3', 'H12:F8'], 'F6:H3 J5:J2');
  for (const key of ['maxMerges', 'maxValidationRanges']) {
    await assert.rejects(book.xlsx.load(bytes, { limits: { [key]: 1 } }), {
      code: 'LIMIT',
      limit: key,
    });
    assert.equal(book.getWorksheet(), held);
  }
  for (const [merges, areas] of [
    [['D6:B3', 'F8:C4'], 'H6:F3'],
    [['XFE3:A1'], 'H6:F3'],
    [['A1:C1048577'], 'H6:F3'],
  ]) {
    await assert.rejects(book.xlsx.load(await fixture(merges, areas)), { code: 'DATA' });
    assert.equal(book.getWorksheet(), held);
  }
  // A merge of another form is skipped.
  const [sheet] = (await new Workbook().xlsx.load(await fixture(['A1:Data!C4'], 'H6'))).worksheets;
  assert.equal(sheet.hasMerges, false);
  // A later area wins its cells. Only an area that cannot be used is skipped.
  for (const [areas, kept] of [
    ['H6:F3 G5:J3', ['F3:F5', 'F6:H6', 'G3:J5']],
    ['F1048577:D3', []],
    ['F3:Data!D6 J5:J2', ['J2:J5']],
  ]) {
    const copy = await new Workbook().xlsx.load(await fixture(['D6:B3'], areas));
    assert.deepEqual(Object.keys(copy.getWorksheet().dataValidations.model), kept);
    assert.equal(copy.getWorksheet().getCell('D6').master.address, 'B3');
  }
});

test('a merge over an occupied cell loads as in ExcelJS, with the master value', async () => {
  const book = await new Workbook().xlsx.load(await fixture(['D6:A1'], 'H6:F3'));
  assert.equal(book.getWorksheet().getCell('B3').value, null);
  assert.equal(book.getWorksheet().getCell('B3').master.address, 'A1');
});

test('full-grid validation and a tall reversed merge stay sparse on import', async () => {
  const bytes = await fixture(['B1048576:B3'], 'XFD1048576:A1');
  const book = await new Workbook().xlsx.load(bytes, {
    limits: { maxCells: 2, maxMerges: 1, maxValidationRanges: 1 },
  });
  const sheet = book.getWorksheet();
  assert.deepEqual(Object.keys(sheet.dataValidations.model), ['A1:XFD1048576']);
  assert.equal(sheet.dataValidations.find('XFD1048576'), sheet.dataValidations.find('A1'));
  assert.equal(sheet.getCell('B1048576').master.address, 'B3');
  assert.equal(sheet.getCell('B1048576').value, 'Heading');
});
