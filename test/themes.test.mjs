import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
const ns = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const xml = `<a:theme xmlns:a="${ns}" name="Custom &amp; Blue"><a:themeElements><a:clrScheme name="Custom"><a:accent1><a:srgbClr val="1248AC"/></a:accent1></a:clrScheme><a:fontScheme name="Sans"/><a:fmtScheme name="Basic"/></a:themeElements></a:theme>`;
function themed() {
  const b = new Workbook();
  b.addWorksheet().getCell('A1').font = { color: { theme: 4 } };
  b.model = { ...b.model, themes: { theme1: xml } };
  return b;
}
function checkOfficeTheme(parts) {
  assert.ok(parts['xl/theme/theme1.xml']);
  assert.match(strFromU8(parts['xl/theme/theme1.xml']), /4F81BD/);
  assert.match(strFromU8(parts['xl/_rels/workbook.xml.rels']), /Target="theme\/theme1.xml"/);
  assert.match(strFromU8(parts['[Content_Types].xml']), /PartName="\/xl\/theme\/theme1.xml"/);
}
test('document export supplies an Office theme without changing the public model', async () => {
  const b = new Workbook();
  b.addWorksheet().getCell('A1').value = 1;
  const parts = unzipSync(await b.xlsx.writeBuffer());
  checkOfficeTheme(parts);
  assert.equal(b.model.themes, undefined);
  delete parts['xl/theme/theme1.xml'];
  await assert.rejects(b.xlsx.load(zipSync(parts)), { code: 'PACKAGE' });
  assert.equal(b.getWorksheet().getCell('A1').value, 1);
});
test('standalone DrawingML theme survives editing until clearThemes restores Office defaults', async () => {
  const b = themed();
  const loaded = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  assert.match(loaded.model.themes.theme1, /1248AC/);
  loaded.getWorksheet().getCell('A1').value = 'changed';
  const parts = unzipSync(await loaded.xlsx.writeBuffer());
  assert.match(strFromU8(parts['xl/theme/theme1.xml']), /Custom &amp; Blue/);
  assert.match(strFromU8(parts['xl/_rels/workbook.xml.rels']), /theme\/theme1.xml/);
  loaded.clearThemes();
  assert.equal(loaded.model.themes, undefined);
  const cleared = unzipSync(await loaded.xlsx.writeBuffer());
  checkOfficeTheme(cleared);
  assert.doesNotMatch(strFromU8(cleared['xl/theme/theme1.xml']), /1248AC/);
  assert.equal(loaded.getWorksheet().getCell('A1').font.color.theme, 4);
});
test('theme model and package checks reject invalid input before publication', async () => {
  const b = themed(),
    sheet = b.getWorksheet(),
    bytes = await b.xlsx.writeBuffer();
  for (const themes of [
    { theme1: '<bad/>' },
    { theme1: xml.replace(ns, 'urn:wrong') },
    {
      theme1: xml.replace(
        'name="Sans"',
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"',
      ),
    },
    { theme1: xml, other: xml },
  ]) {
    assert.throws(() => {
      b.model = { ...b.model, themes };
    });
    assert.equal(b.getWorksheet(), sheet);
  }
  await assert.rejects(b.xlsx.load(bytes, { limits: { maxThemeBytes: 8 } }), {
    code: 'LIMIT',
    limit: 'maxThemeBytes',
  });
  const files = unzipSync(bytes);
  files['xl/theme/theme1.xml'] = strToU8('<!DOCTYPE theme>' + xml);
  await assert.rejects(b.xlsx.load(zipSync(files)), { code: 'XML' });
  assert.equal(b.getWorksheet(), sheet);
});
