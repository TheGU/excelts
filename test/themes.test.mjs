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
  const copy = await new Workbook().xlsx.load(zipSync(parts));
  assert.equal(copy.model.themes, undefined);
  assert.equal(copy.getWorksheet().getCell('A1').value, 1);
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

const familyNamespace = 'http://schemas.microsoft.com/office/thememl/2012/main';
const familyUri = '{05A4C25C-085E-4340-85A3-A5531E510DB2}';
const familyId = '{11111111-2222-3333-4444-555555555555}';
const variantId = '{66666666-7777-8888-9999-AAAAAAAAAAAA}';
const family =
  '<f:themeFamily xmlns:f="' +
  familyNamespace +
  '" name="Blue &amp; &quot;Gold&quot; &lt;7&gt; _x005F_x000D_" id="' +
  familyId +
  '" vid="' +
  variantId +
  '"/>';
const extension = (child = family, uri = familyUri) => `<a:ext uri="${uri}">${child}</a:ext>`;
const list = (child = extension()) => `<a:extLst>${child}</a:extLst>`;
const withExtension = (value) => xml.replace('</a:theme>', value + '</a:theme>');
const part = 'xl/theme/theme1.xml';

test('theme family import normalizes the namespace prefix and protects literal escape sequences', async () => {
  const source = themed(),
    files = unzipSync(await source.xlsx.writeBuffer());
  files[part] = strToU8(withExtension(list(extension(family, familyUri.toLowerCase()))));
  const saved = await new Workbook().xlsx.load(zipSync(files));
  const normalized = saved.model.themes.theme1;
  assert.ok(normalized.includes(`<a:ext uri="${familyUri}">`));
  assert.ok(normalized.includes(`<thm15:themeFamily xmlns:thm15="${familyNamespace}"`));
  assert.ok(normalized.includes('name="Blue &amp; &quot;Gold&quot; &lt;7&gt; _x005F_x000D_"'));
  assert.ok(normalized.includes(`id="${familyId}" vid="${variantId}"`));
  saved.getWorksheet().getCell('B2').value = 'edited';
  const copy = new Workbook();
  copy.model = saved.model;
  const bytes = await copy.xlsx.writeBuffer();
  assert.equal(strFromU8(unzipSync(bytes)[part]), normalized);
  const again = await new Workbook().xlsx.load(bytes);
  assert.equal(again.model.themes.theme1, normalized);
  again.clearThemes();
  checkOfficeTheme(unzipSync(await again.xlsx.writeBuffer()));
});

test('a theme family keeps only its three attributes, without unrelated extensions or package references', async () => {
  const book = themed();
  const annotated = family.replace(
    '/>',
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId77" extra="ignored"/>',
  );
  const sibling = extension('<custom xmlns="urn:vendor">discarded</custom>', '{abc}');
  const theme1 = withExtension(list(sibling + extension(annotated) + sibling));
  book.model = { ...book.model, themes: { theme1 } };
  const output = strFromU8(unzipSync(await book.xlsx.writeBuffer())[part]);
  assert.equal(output.match(/<a:ext /g)?.length, 1);
  assert.match(output, /thm15:themeFamily/);
  assert.doesNotMatch(output, /rId77|relationships|ignored|discarded|urn:vendor/);
});

test('unrecognized, invalid, nested and ambiguous family records leave the base theme intact', () => {
  const book = themed();
  const original = book.model.themes.theme1;
  for (const content of [
    list(extension(family, '{other}')),
    list(extension(family.replace(familyNamespace, 'urn:other'))),
    list(extension(family.replace('themeFamily', 'other'))),
    list(extension(family.replace(familyId, 'not-a-guid'))),
    list(extension(family.replace(variantId, '123'))),
    list(extension(family.replace('name=', 'other='))),
    list(extension(family.replace('Blue', '_xD800_'))),
    list(extension(family.replace(familyId, familyId + '&quot;extra'))),
    list(extension(family.replace('/>', '>unexpected</f:themeFamily>'))),
    list(extension(family.replace('/>', '><a:custom/></f:themeFamily>'))),
    list(extension(family + family)),
    list(extension() + extension()),
    list() + list(),
  ]) {
    book.model = { ...book.model, themes: { theme1: withExtension(content) } };
    assert.equal(book.model.themes.theme1, original, content);
  }
  book.model = {
    ...book.model,
    themes: { theme1: xml.replace('name="Sans"/>', 'name="Sans">' + list() + '</a:fontScheme>') },
  };
  assert.equal(book.model.themes.theme1, original);
});

test('normalization of a recognized theme extension respects the output size limit and rolls back', async () => {
  const target = themed(),
    sheet = target.getWorksheet(),
    files = unzipSync(await target.xlsx.writeBuffer());
  const compact = withExtension(list());
  files[part] = strToU8(compact);
  const bytes = zipSync(files);
  await assert.rejects(target.xlsx.load(bytes, { limits: { maxThemeBytes: files[part].length } }), {
    code: 'LIMIT',
    limit: 'maxThemeBytes',
  });
  assert.equal(target.getWorksheet(), sheet);
  assert.doesNotMatch(target.model.themes.theme1, /themeFamily/);
});

test('workbook theme arrays normalize to a single linked part or the default theme', async () => {
  const book = themed();
  book.model = { ...book.model, themes: [] };
  assert.equal(book.model.themes, undefined);
  checkOfficeTheme(unzipSync(await book.xlsx.writeBuffer()));
  book.model = { ...book.model, themes: [xml] };
  assert.match(book.model.themes.theme1, /1248AC/);
  const parts = unzipSync(await book.xlsx.writeBuffer());
  assert.match(strFromU8(parts['xl/theme/theme1.xml']), /1248AC/);
  assert.match(strFromU8(parts['xl/_rels/workbook.xml.rels']), /Target="theme\/theme1.xml"/);
  assert.equal(parts['xl/theme/0.xml'], undefined);
  const original = book.getWorksheet();
  for (const themes of [
    [xml, xml],
    ['<bad/>'],
    [null],
    new Array(1),
    Object.assign([], { theme1: xml }),
  ]) {
    assert.throws(() => {
      book.model = { ...book.model, themes };
    });
    assert.equal(book.getWorksheet(), original);
    assert.match(book.model.themes.theme1, /1248AC/);
  }
});
