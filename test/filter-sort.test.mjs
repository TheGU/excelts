import test from 'node:test';
import assert from 'node:assert/strict';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';
import { PassThrough } from 'node:stream';

const path = 'xl/worksheets/sheet1.xml';
const list =
  '<filterColumn colId="0"><filters><filter val="Pen"/><filter val="Pad"/></filters></filterColumn>';
const first = '<sortCondition descending="1" ref="B2:B4"/>';
const order =
  '<sortState caseSensitive="1" ref="A1:B4">' +
  first +
  '<sortCondition descending="0" ref="A2:A4" customList="Pen,Ink,Pad"/></sortState>';
const sortState = {
  ref: 'A1:B4',
  caseSensitive: true,
  conditions: [
    { ref: 'B2:B4', descending: true },
    { ref: 'A2:A4', descending: false, customList: 'Pen,Ink,Pad' },
  ],
};

async function fixture(content = list + order) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Stock');
  sheet.addRows([
    ['Name', 'Count'],
    ['Pen', 3],
    ['Ink', 3],
    ['Pad', 1],
  ]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'A1:B4';
  const files = unzipSync(await book.xlsx.writeBuffer());
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      '<autoFilter ref="A1:B4"/>',
      () => '<autoFilter ref="A1:B4">' + content + '</autoFilter>',
    ),
  );
  return zipSync(files);
}
const read = async (book) =>
  (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();

test('reversed worksheet and database references resolve to the same filter with criteria', async () => {
  const files = unzipSync(await fixture());
  files[path] = strToU8(
    strFromU8(files[path]).replace('<autoFilter ref="A1:B4"', '<autoFilter ref="B4:A1"'),
  );
  // The fixture brings its own database name. Replace it with each case.
  const original = strFromU8(files['xl/workbook.xml']).replace(
    /<definedNames>.*<\/definedNames>/,
    '',
  );
  const withDatabase = (ref) => {
    const database =
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Stock!' +
      ref +
      '</definedName>';
    files['xl/workbook.xml'] = strToU8(
      original.replace(
        '</workbook>',
        () => '<definedNames>' + database + '</definedNames></workbook>',
      ),
    );
    return zipSync(files);
  };
  const book = await new Workbook().xlsx.load(withDatabase('$A$4:$B$1'));
  const sheet = book.getWorksheet();
  for (const tab of [sheet, await read(book)]) {
    assert.equal(tab.autoFilter, 'A1:B4');
    assert.deepEqual(tab.model.autoFilterCriteria.sortState, sortState);
    assert.deepEqual(tab.model.autoFilterCriteria.columns[0].filters.values, ['Pen', 'Pad']);
    assert.equal(tab.getCell('A1').value, 'Name');
  }
  // Excel can leave a stale database name behind. The worksheet range wins.
  const stale = (await new Workbook().xlsx.load(withDatabase('B5:A1'))).getWorksheet();
  assert.equal(stale.autoFilter, 'A1:B4');
  assert.deepEqual(stale.model.autoFilterCriteria.sortState, sortState);
});

test('worksheet filter saves ordered sort keys independently of hidden rows and data edits', async () => {
  const bytes = await fixture();
  const book = await new Workbook().xlsx.load(bytes);
  const sheet = book.getWorksheet();
  assert.deepEqual(sheet.model.autoFilterCriteria.sortState, sortState);
  sheet.getCell('B4').value = 42;
  const copy = await read(book);
  assert.deepEqual(copy.model.autoFilterCriteria.sortState, sortState);
  assert.deepEqual(copy.model.autoFilterCriteria.columns[0].filters.values, ['Pen', 'Pad']);
  assert.equal(copy.getCell('B4').value, 42);
  assert.equal(copy.getRow(3).hidden, true);
  const ignored = (
    await new Workbook().xlsx.load(bytes, { ignoreNodes: ['autoFilter'] })
  ).getWorksheet();
  assert.equal(ignored.model.autoFilterCriteria, undefined);
  assert.equal(ignored.getRow(3).hidden, true);
  sheet.autoFilter = 'A1:B4';
  assert.equal((await read(book)).model.autoFilterCriteria, undefined);
});

test('standalone sort keys in an autoFilter support horizontal sorts and escaped custom lists', async () => {
  const book = await new Workbook().xlsx.load(await fixture(order));
  const sheet = book.getWorksheet();
  const model = sheet.model;
  const horizontal = {
    ref: 'A2:B4',
    columnSort: true,
    caseSensitive: false,
    sortMethod: 'stroke',
    conditions: [{ ref: 'A3:B3', sortBy: 'value', customList: 'A&B,"B",_x0041_' }],
  };
  model.autoFilterCriteria.sortState = structuredClone(horizontal);
  sheet.model = model;
  model.autoFilterCriteria.sortState.conditions[0].customList = 'x';
  assert.deepEqual((await read(book)).model.autoFilterCriteria, {
    ref: 'A1:B4',
    columns: [],
    sortState: horizontal,
  });
  const bad = sheet.model;
  bad.autoFilterCriteria.sortState.conditions[0].ref = 'A3:A4';
  assert.throws(() => {
    sheet.model = bad;
  });
  assert.deepEqual(sheet.model.autoFilterCriteria.sortState, horizontal);
});

test('malformed worksheet sort records are skipped and the filter range stays', async () => {
  const repeated = await new Workbook().xlsx.load(await fixture(order + order));
  assert.deepEqual(repeated.getWorksheet().model.autoFilterCriteria.sortState, sortState);
  for (const content of [
    '<sortState ref="A1:B4">' + first.repeat(65) + '</sortState>',
    '<sortState ref="A1:B4"/>',
    order.replace('caseSensitive="1"', 'caseSensitive="2"'),
    order.replace('caseSensitive="1"', 'sortMethod="unknown"'),
    order.replace('ref="A1:B4"', 'ref="A1:C4"'),
    order.replace('B2:B4', 'C2:C4'),
    order.replace('B2:B4', 'A2:B4'),
    order.replace(first, '<sortCondition/>'),
    order.replace(first, '<sortCondition ref="B2:B4" sortBy="icon"/>'),
    order.replace(first, '<sortCondition ref="B2:B4" dxfId="0"/>'),
    order.replace(first, '<sortCondition ref="B2:B4"><other/></sortCondition>'),
    order.replace(first, '<sortCondition xmlns="urn:other" ref="B2:B4"/>'),
  ]) {
    const sheet = (await new Workbook().xlsx.load(await fixture(content))).getWorksheet();
    assert.equal(sheet.autoFilter, 'A1:B4');
    assert.equal(sheet.model.autoFilterCriteria?.sortState, undefined, content);
  }
});

test('both writers name the range of each filter and loads keep it out of the names', async () => {
  const fill = (book) => {
    const first = book.addWorksheet("O'Brien");
    first.autoFilter = 'A1:C5';
    const plain = book.addWorksheet('Plain');
    const last = book.addWorksheet('Data');
    last.autoFilter = { from: { row: 2, column: 2 }, to: { row: 9, column: 4 } };
    return [first, plain, last];
  };
  const book = new Workbook();
  fill(book);
  const streamed = new stream.xlsx.WorkbookWriter({ stream: new PassThrough() });
  const chunks = [];
  streamed.stream.on('data', (chunk) => chunks.push(chunk));
  for (const sheet of fill(streamed)) sheet.commit();
  await streamed.commit();
  for (const bytes of [await book.xlsx.writeBuffer(), Buffer.concat(chunks)]) {
    const xml = strFromU8(unzipSync(bytes)['xl/workbook.xml']);
    const name = '<definedName name="_xlnm._FilterDatabase" localSheetId=';
    assert.ok(xml.includes(`${name}"0" hidden="1">'O''Brien'!$A$1:$C$5</definedName>`), xml);
    assert.ok(xml.includes(`${name}"2" hidden="1">'Data'!$B$2:$D$9</definedName>`), xml);
    assert.equal(xml.split('_FilterDatabase').length, 3);
    const loaded = await new Workbook().xlsx.load(bytes);
    assert.deepEqual(loaded.definedNames.model, []);
    assert.equal(loaded.getWorksheet('Data').autoFilter, 'B2:D9');
    const again = strFromU8(unzipSync(await loaded.xlsx.writeBuffer())['xl/workbook.xml']);
    assert.equal(again.split('_FilterDatabase').length, 3);
  }
});

test('the database name in a model from ExcelJS makes way for the one of the filter', async () => {
  const book = new Workbook();
  book.addWorksheet('Stock').autoFilter = 'A1:B4';
  book.addWorksheet('Plain').getCell('A1').value = 1;
  // ExcelJS 4.4.0 loads the name like any other and joins those of all sheets.
  const names = [
    { name: 'Rate', ranges: ['Stock!$D$1'] },
    { name: '_xlnm._FilterDatabase', ranges: ['Stock!$A$1:$B$9', 'Plain!$A$1:$C$3'] },
  ];
  const copy = new Workbook();
  copy.model = { ...book.model, definedNames: names };
  const assigned = new Workbook();
  assigned.model = book.model;
  assigned.definedNames.model = names;
  for (const target of [copy, assigned]) {
    assert.deepEqual(target.definedNames.model, names.slice(0, 1));
    const xml = strFromU8(unzipSync(await target.xlsx.writeBuffer())['xl/workbook.xml']);
    assert.deepEqual(xml.match(/<definedName [^>]*_FilterDatabase.*?<\/definedName>/g), [
      `<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'Stock'!$A$1:$B$4</definedName>`,
    ]);
    for (const name of ['_xlnm.Print_Area', '_xlnm._FilterDatabase2', '_xlnm.Criteria'])
      assert.throws(
        () => (target.definedNames.model = [{ name, ranges: ['Stock!$A$1'] }]),
        /Invalid defined name/,
      );
    assert.throws(
      () => target.definedNames.add('Stock!A1', '_xlnm._FilterDatabase'),
      /Invalid defined name/,
    );
    assert.deepEqual(target.definedNames.model, names.slice(0, 1));
  }
});
