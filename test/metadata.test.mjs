import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, XlsxReadError } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const props = {
  creator: 'Ada & 李',
  lastModifiedBy: 'Editor',
  title: 'Test <workbook>',
  subject: '_x0041_',
  description: 'One\nTwo',
  keywords: 'test',
  category: 'Report',
  company: 'Company',
  manager: 'Manager',
  created: new Date('2022-01-01T12:00:00Z'),
  modified: new Date('2024-02-29T12:00:00Z'),
  lastPrinted: new Date('2024-01-02T12:00:00Z'),
};
const views = [
  { x: -15, y: 20, width: 14000, height: 8000, activeTab: 1, firstSheet: 0, visibility: 'visible' },
];
function sample() {
  const book = Object.assign(new Workbook(), props, {
    views,
    calcProperties: { fullCalcOnLoad: false },
  });
  book.addWorksheet('One');
  book.addWorksheet('Two');
  return book;
}
test('core and app properties, windows and calculation preferences survive XLSX load', async () => {
  const bytes = await sample().xlsx.writeBuffer();
  const copy = await new Workbook().xlsx.load(bytes);
  for (const [key, value] of Object.entries(props)) assert.deepEqual(copy[key], value, key);
  assert.deepEqual(copy.views, views);
  assert.equal(copy.calcProperties.fullCalcOnLoad, false);
  const parts = unzipSync(bytes);
  assert.match(strFromU8(parts['xl/workbook.xml']), /xWindow="-15".*windowWidth="14000"/);
  assert.match(strFromU8(parts['docProps/core.xml']), /xsi:type="dcterms:W3CDTF"/);
});
test('bad metadata never leaks source values or changes the target', async () => {
  const parts = unzipSync(await sample().xlsx.writeBuffer());
  const name = 'docProps/core.xml';
  parts[name] = strToU8(
    strFromU8(parts[name]).replace(props.created.toISOString(), 'privateMarker'),
  );
  const dest = new Workbook();
  dest.creator = 'before';
  const old = dest.addWorksheet('Old');
  await assert.rejects(
    dest.xlsx.load(zipSync(parts)),
    (e) => e instanceof XlsxReadError && !e.message.includes('privateMarker'),
  );
  assert.equal(dest.creator, 'before');
  assert.equal(dest.getWorksheet(), old);
});
test('absent document properties clear previous values and invalid settings reject export', async () => {
  const dest = sample();
  const source = new Workbook();
  source.addWorksheet();
  await dest.xlsx.load(await source.xlsx.writeBuffer());
  assert.equal(dest.title, undefined);
  assert.equal(dest.lastPrinted, undefined);
  for (const view of [{ x: NaN }, { width: -10 }, { activeTab: 1.5 }, { visibility: 'invalid' }]) {
    source.views = [view];
    await assert.rejects(source.xlsx.writeBuffer(), RangeError);
  }
  source.views = [];
  source.created = new Date(NaN);
  await assert.rejects(source.xlsx.writeBuffer(), RangeError);
});
