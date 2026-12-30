import test from 'node:test';
import assert from 'node:assert/strict';
import { Readable } from 'node:stream';
import { Workbook } from '@thegu/excelts';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';

async function source() {
  const b = new Workbook(),
    s = b.addWorksheet('Example');
  s.views = [{ state: 'frozen', ySplit: 1 }];
  s.getColumn(1).width = 22;
  s.getCell('A1').value = { text: 'Go', hyperlink: 'https://example.org/' };
  s.getCell('A2').value = 'Value';
  s.autoFilter = 'A1:A2';
  s.getCell('B1').dataValidation = { type: 'list', formulae: ['"a,b"'] };
  s.mergeCells('C1:D1');
  s.getCell('C1').value = 'Keep';
  s.addTable({ name: 'Items', ref: 'A4', columns: [{ name: 'Item' }], rows: [['Pen']] });
  s.addConditionalFormatting({ ref: 'A1:A2', rules: [{ type: 'dataBar', gradient: false }] });
  const id = b.addImage({ extension: 'gif', buffer: new Uint8Array([71, 73, 70]) });
  s.addBackgroundImage(id);
  s.addImage(id, 'B4:D5');
  b.addWorksheet('Other').getCell('A1').value = 'Other';
  return b.xlsx.writeBuffer();
}
test('selective worksheet import applies per operation and leaves neighboring values intact', async () => {
  const b = new Workbook(),
    bytes = await source();
  const ignoreNodes = [
    'cols',
    'sheetViews',
    'mergeCells',
    'dataValidations',
    'autoFilter',
    'hyperlinks',
    'tableParts',
    'conditionalFormatting',
    'drawing',
    'picture',
  ];
  const pending = b.xlsx.read(Readable.from([bytes]), { ignoreNodes });
  ignoreNodes.length = 0;
  const s = (await pending).getWorksheet();
  assert.equal(s.getColumn(1).width, undefined);
  assert.equal(s.views.length, 0);
  assert.equal(s.autoFilter, undefined);
  assert.equal(s.getCell('A1').value, 'Go');
  assert.equal(s.getCell('D1').isMerged, false);
  assert.equal(s.getCell('B1').dataValidation, undefined);
  assert.equal(s.getCell('C1').value, 'Keep');
  assert.equal(s.getCell('A5').value, 'Pen');
  assert.equal(s.getTables().length, 0);
  assert.equal(s.conditionalFormattings.length, 0);
  assert.equal(s.getImages().length, 0);
  assert.equal(s.getBackgroundImageId(), undefined);
  assert.equal(b.getWorksheet(2).getCell('A1').value, 'Other');
  const fresh = (
    await b.xlsx.load(bytes, { ignoreNodes: ['row', 'unknown', 'extLst'] })
  ).getWorksheet();
  assert.equal(fresh.getImages().length, 1);
  assert.equal(fresh.getCell('D1').isMerged, true);
  assert.equal(fresh.getCell('A1').hyperlink, 'https://example.org/');
  assert.equal(fresh.conditionalFormattings[0].rules[0].type, 'dataBar');
  assert.equal(fresh.getTables().length, 1);
});
test('skipping sheetData leaves sheet structure and independent metadata', async () => {
  const b = await new Workbook().xlsx.load(await source(), {
    ignoreNodes: ['sheetData', 'mergeCells'],
  });
  assert.equal(b.getWorksheet().rowCount, 0);
  assert.equal(b.getWorksheet(2).rowCount, 0);
  assert.equal(b.getWorksheet().getColumn(1).width, 22);
  assert.equal(b.getWorksheet().getImages().length, 1);
  assert.equal(b.getWorksheet().getCell('B1').dataValidation.type, 'list');
});
test('ignored sections skip semantic decoding and retain structural safeguards', async () => {
  const b = new Workbook(),
    bytes = await source();
  const parts = unzipSync(bytes),
    path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(parts[path]);
  parts[path] = strToU8(xml.replace('type="list"', 'type="unknown"'));
  const partial = (await new Workbook().xlsx.load(zipSync(parts))).getWorksheet();
  assert.equal(partial.getCell('B1').dataValidation, undefined);
  assert.equal(partial.getCell('C1').value, 'Keep');
  const sheet = (
    await b.xlsx.load(zipSync(parts), { ignoreNodes: ['dataValidations'] })
  ).getWorksheet();
  for (const ignoreNodes of ['cols', [42], null])
    await assert.rejects(b.xlsx.load(bytes, { ignoreNodes }), RangeError);
  await assert.rejects(
    b.xlsx.load(bytes, { ignoreNodes: ['sheetData'], limits: { maxCells: 1 } }),
    { code: 'LIMIT', limit: 'maxCells' },
  );
  parts[path] = strToU8(xml.replace('</dataValidations>', '</invalid>'));
  await assert.rejects(b.xlsx.load(zipSync(parts), { ignoreNodes: ['dataValidations'] }), {
    code: 'XML',
  });
  assert.equal(b.getWorksheet(), sheet);
});
