import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8, strToU8, zipSync } from 'fflate';

const styles = (bytes) => strFromU8(unzipSync(bytes)['xl/styles.xml']);
const load = (bytes) => new Workbook().xlsx.load(bytes);
const link = { text: 'Go', hyperlink: 'https://example.org/' };
const look = { color: { theme: 10 }, underline: true };
function book() {
  const w = new Workbook(),
    s = w.addWorksheet('One');
  s.getCell('A1').value = link;
  s.getCell('A2').value = link;
  s.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };
  s.getCell('A2').numFmt = '0.00';
  s.getCell('A3').value = link;
  s.getCell('A3').font = { name: 'Arial', size: 9 };
  s.getCell('A4').value = 'plain';
  s.getCell('A5').value = { formula: '1+1', result: 2, hyperlink: '#One!A1' };
  s.getCell('B1').value = link;
  s.mergeCells('B1:C1');
  return { w, s };
}
const cellStyles = (xml) => /<cellStyles .*<\/cellStyles>/.exec(xml)[0];

test('without the option a link writes the same bytes as before', async () => {
  const { w } = book();
  const plain = await w.xlsx.writeBuffer();
  assert.deepEqual(await w.xlsx.writeBuffer({ linkStyle: false }), plain);
  assert.deepEqual(await w.xlsx.writeBuffer({ linkStyle: null }), plain);
  assert.doesNotMatch(styles(plain), /Hyperlink/);
  await assert.rejects(w.xlsx.writeBuffer({ linkStyle: 'yes' }), TypeError);
});

test('links without a font take the Hyperlink style and keep their other format', async () => {
  const { w, s } = book();
  const bytes = await w.xlsx.writeBuffer({ linkStyle: true });
  assert.equal(s.getCell('A1').font, undefined);
  assert.match(
    cellStyles(styles(bytes)),
    /count="2">.*<cellStyle name="Hyperlink" xfId="1" builtinId="8"\/>/,
  );
  const copy = (await load(bytes)).getWorksheet();
  for (const address of ['A1', 'A2', 'A5', 'B1']) {
    const { font } = copy.getCell(address);
    assert.deepEqual(font.color, look.color, address);
    assert.equal(font.underline, true, address);
    assert.equal(font.name, 'Calibri', address);
  }
  assert.equal(copy.getCell('A2').numFmt, '0.00');
  assert.equal(copy.getCell('A2').fill.fgColor.argb, 'FFFFFF00');
  assert.equal(copy.getCell('A3').font.name, 'Arial');
  assert.equal(copy.getCell('A3').font.underline, undefined);
  assert.equal(copy.getCell('A4').font, undefined);
});

test('a workbook without links keeps its bytes', async () => {
  const w = new Workbook();
  w.addWorksheet().getCell('A1').value = 'plain';
  assert.deepEqual(await w.xlsx.writeBuffer({ linkStyle: true }), await w.xlsx.writeBuffer());
});

test('the link font follows the default font, and useStyles false wins', async () => {
  const { w } = book();
  w.defaultFont = { name: 'Arial', size: 10, color: { argb: 'FF000000' } };
  const copy = await load(await w.xlsx.writeBuffer({ linkStyle: true }));
  assert.deepEqual(copy.getWorksheet().getCell('A1').font, { name: 'Arial', size: 10, ...look });
  const bare = await w.xlsx.writeBuffer({ linkStyle: true, useStyles: false });
  assert.deepEqual(bare, await w.xlsx.writeBuffer({ useStyles: false }));
});

test('a second save reuses the Hyperlink style of the file', async () => {
  const first = await load(await book().w.xlsx.writeBuffer({ linkStyle: true }));
  first.getWorksheet().getCell('D1').value = link;
  const bytes = await first.xlsx.writeBuffer({ linkStyle: true });
  assert.equal(cellStyles(styles(bytes)).match(/<cellStyle /g).length, 2);
  assert.deepEqual((await load(bytes)).getWorksheet().getCell('D1').font.color, look.color);

  // A localized name and another font stay as they are.
  const parts = unzipSync(bytes);
  parts['xl/styles.xml'] = strToU8(
    styles(bytes).replace('name="Hyperlink"', 'name="Lien"').replaceAll('theme="10"', 'theme="4"'),
  );
  const other = await load(zipSync(parts));
  other.getWorksheet().getCell('E1').value = link;
  const saved = await other.xlsx.writeBuffer({ linkStyle: true });
  assert.doesNotMatch(styles(saved), /name="Hyperlink"/);
  assert.deepEqual((await load(saved)).getWorksheet().getCell('E1').font.color, { theme: 4 });
});

test('the part writers take the option too', async () => {
  const { w } = book();
  const model = w.model;
  const parts = new Map();
  const sink = { append: (data, { name }) => parts.set(name, data) };
  w.xlsx.prepareModel(model, { linkStyle: true });
  await w.xlsx.addStyles(sink, model);
  assert.match(parts.get('xl/styles.xml'), /name="Hyperlink"/);
});

test('the streaming writer styles links, with the default font at commit of the file', async () => {
  for (const useStyles of [true, false]) {
    const writer = new stream.xlsx.WorkbookWriter({ useStyles, linkStyle: true });
    const chunks = [];
    writer.stream.on('data', (chunk) => chunks.push(chunk));
    const sheet = writer.addWorksheet('Sheet');
    sheet.addRow([link, 'plain']).commit();
    writer.defaultFont = { name: 'Arial', size: 10 };
    await writer.commit();
    const bytes = Buffer.concat(chunks);
    const cell = (await load(bytes)).getWorksheet().getCell('A1');
    if (useStyles) assert.deepEqual(cell.font, { name: 'Arial', size: 10, ...look });
    else assert.doesNotMatch(styles(bytes), /Hyperlink/);
  }
  assert.throws(() => new stream.xlsx.WorkbookWriter({ linkStyle: 'yes' }), TypeError);
});
