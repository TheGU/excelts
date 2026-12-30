import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const key = 'xl/worksheets/sheet1.xml';
const columns =
  '<filterColumn colId="1" showButton="false" hiddenButton="1"/>' +
  '<filterColumn colId="0" hiddenButton="0" showButton="true"><filters blank="1">' +
  '<filter val="R&amp;D"/><filter val="_x005F_x0041_"/><filter val="李"/>' +
  '</filters></filterColumn>';
async function fixture(content = columns) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRows([
    ['label', 'dept', 'amount'],
    ['B', 'R&D', 2],
    ['C', 'Finance', 3],
    ['D', null, 4],
  ]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'B1:C4';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[key]);
  assert.match(xml, /<autoFilter ref="B1:C4"\/>/);
  files[key] = strToU8(
    xml.replace(
      '<autoFilter ref="B1:C4"/>',
      () => '<autoFilter ref="B1:C4">' + content + '</autoFilter>',
    ),
  );
  return zipSync(files);
}
const xmlOf = async (book) => strFromU8(unzipSync(await book.xlsx.writeBuffer())[key]);

test('worksheet lists retain range-relative columns, explicit buttons and escaped choices', async () => {
  let book = await new Workbook().xlsx.load(await fixture());
  for (let i = 0; i < 3; i++) {
    const sheet = book.getWorksheet();
    assert.equal(sheet.autoFilter, 'B1:C4');
    assert.equal(sheet.getRow(3).hidden, true);
    assert.equal(sheet.getCell('B3').value, 'Finance');
    sheet.getCell('B2').value = 'Other';
    assert.equal(sheet.getRow(2).hidden, false);
    const xml = await xmlOf(book);
    assert.match(xml, /<filterColumn colId="1" hiddenButton="1" showButton="0"\/>/);
    assert.match(
      xml,
      /<filterColumn colId="0" hiddenButton="0" showButton="1"><filters blank="1"><filter val="R&amp;D"\/><filter val="_x005F_x0041_"\/><filter val="李"\/><\/filters>/,
    );
    book = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  }
});

test('changing the range or ignoring filters clears criteria but leaves hidden rows alone', async () => {
  const bytes = await fixture();
  const skipped = await new Workbook().xlsx.load(bytes, { ignoreNodes: ['autoFilter'] });
  assert.equal(skipped.getWorksheet().autoFilter, undefined);
  assert.equal(skipped.getWorksheet().getRow(3).hidden, true);
  assert.doesNotMatch(await xmlOf(skipped), /<autoFilter/);
  for (const value of [undefined, 'B1:D5', { from: 'B1', to: 'C4' }]) {
    const book = await new Workbook().xlsx.load(bytes);
    const sheet = book.getWorksheet();
    assert.throws(() => {
      sheet.autoFilter = 'bad';
    });
    assert.match(await xmlOf(book), /<filters /);
    sheet.autoFilter = value;
    assert.doesNotMatch(await xmlOf(book), /<filterColumn/);
    assert.equal(sheet.getRow(3).hidden, true);
  }
});

test('filter model snapshots detach and cannot apply a stale list to another range', async () => {
  const book = await new Workbook().xlsx.load(await fixture());
  const copy = new Workbook();
  copy.model = book.model;
  const sheet = copy.getWorksheet();
  const model = sheet.model;
  const choices = model.autoFilterCriteria.columns[1].filters.values;
  assert.deepEqual(choices, ['R&D', '_x0041_', '李']);
  choices[0] = 'changed';
  assert.match(await xmlOf(copy), /R&amp;D/);
  sheet.model = model;
  choices[0] = 'later';
  assert.match(await xmlOf(copy), /val="changed"/);
  const invalid = sheet.model;
  invalid.autoFilterCriteria.columns[1].colId = 2;
  assert.throws(() => {
    sheet.model = invalid;
  });
  assert.match(await xmlOf(copy), /val="changed"/);
  sheet.model = { ...sheet.model, autoFilter: 'A1:B4' };
  assert.doesNotMatch(await xmlOf(copy), /<filterColumn/);
});

test('unsupported and malformed list criteria are skipped without losing the range or rows', async () => {
  const column = (content) => '<filterColumn colId="0">' + content + '</filterColumn>';
  const list = (content) => column('<filters>' + content + '</filters>');
  const repeated = (
    await new Workbook().xlsx.load(await fixture(columns + columns))
  ).getWorksheet();
  assert.equal(repeated.model.autoFilterCriteria.columns.length, 2);
  for (const content of [
    '<filterColumn/>',
    '<filterColumn colId="2"/>',
    '<filterColumn colId="-1"/>',
    '<filterColumn colId="0" hiddenButton="x"/>',
    column('<filters blank="yes"/>'),
    column('<filters/><filters/>'),
    column('<customFilters/>'),
    list('<dateGroupItem year="2026"/>'),
    list('<filter/>'),
    list('<filter val="x"><other/></filter>'),
    list('<filter xmlns="urn:other" val="x"/>'),
    '<filterColumn xmlns="urn:other" colId="1"/>',
    '<sortState/>',
  ]) {
    const sheet = (await new Workbook().xlsx.load(await fixture(content))).getWorksheet();
    assert.equal(sheet.autoFilter, 'B1:C4');
    assert.equal(sheet.getRow(3).hidden, true);
    assert.deepEqual(sheet.model.autoFilterCriteria?.columns ?? [], [], content);
  }
});

test('blank-only and empty string choices stay distinct and limits include skipped list entries', async () => {
  const values =
    '<filterColumn colId="0"><filters blank="true"/></filterColumn>' +
    '<filterColumn colId="1"><filters blank="0"><filter val=""/></filters></filterColumn>';
  const book = await new Workbook().xlsx.load(await fixture(values));
  assert.deepEqual(book.getWorksheet().model.autoFilterCriteria.columns, [
    { colId: 0, filters: { blank: true, values: [] } },
    { colId: 1, filters: { blank: false, values: [''] } },
  ]);
  const xml = await xmlOf(book);
  assert.match(xml, /<filters blank="1"><\/filters>/);
  assert.match(xml, /<filters blank="0"><filter val=""\/>/);
  const limits = { maxElements: 500 };
  await new Workbook().xlsx.load(await fixture(), { limits });
  const bytes = await fixture(
    '<filterColumn colId="0"><filters>' +
      '<filter val="a"/>'.repeat(501) +
      '</filters></filterColumn>',
  );
  for (const ignoreNodes of [[], ['autoFilter']])
    await assert.rejects(book.xlsx.load(bytes, { limits, ignoreNodes }), {
      code: 'LIMIT',
      limit: 'maxElements',
    });
});

test('filter mode follows the worksheet range and respects selective reads', async () => {
  const files = unzipSync(await fixture());
  const xml = strFromU8(files[key]);
  const withMode = (mode) => {
    const marker = '<sheetPr filterMode="' + mode + '"';
    const source = xml.includes('<sheetPr>')
      ? xml.replace('<sheetPr>', marker + '>')
      : xml.replace('<dimension ', marker + '/><dimension ');
    assert.notEqual(source, xml);
    files[key] = strToU8(source);
    return zipSync(files);
  };
  const bytes = withMode('true');
  const book = await new Workbook().xlsx.load(bytes);
  assert.match(await xmlOf(book), /<sheetPr filterMode="1"/);
  book.getWorksheet().autoFilter = undefined;
  assert.doesNotMatch(await xmlOf(book), /filterMode/);
  for (const node of ['autoFilter', 'sheetPr']) {
    const copy = await new Workbook().xlsx.load(bytes, { ignoreNodes: [node] });
    const xml = await xmlOf(copy);
    assert.doesNotMatch(xml, /filterMode/);
    assert.equal(xml.includes('<filterColumn'), node === 'sheetPr');
  }
  assert.match(
    await xmlOf(await new Workbook().xlsx.load(withMode('0'))),
    /<sheetPr filterMode="0"/,
  );
  const unknown = await new Workbook().xlsx.load(withMode('maybe'));
  assert.match(await xmlOf(unknown), /<sheetPr filterMode="0"/);
});
