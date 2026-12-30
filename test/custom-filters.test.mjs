import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const sheetPath = 'xl/worksheets/sheet1.xml';
const tablePath = 'xl/tables/table1.xml';
const operators = [
  'equal',
  'notEqual',
  'lessThan',
  'lessThanOrEqual',
  'greaterThan',
  'greaterThanOrEqual',
];
const range = {
  and: true,
  rules: [
    { operator: 'greaterThanOrEqual', value: '01' },
    { operator: 'lessThan', value: '3' },
  ],
};
const pattern = { rules: [{ value: 'S*' }, { operator: 'equal', value: 'R&~? _x0041_' }] };
const conditions =
  '<customFilters and="1"><customFilter operator="greaterThanOrEqual" val="01"/><customFilter operator="lessThan" val="3"/></customFilters>';

async function fixture(custom = conditions) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Sales');
  sheet.addRows([['Cost'], [2], [3], [1]]);
  sheet.getRow(3).hidden = true;
  sheet.autoFilter = 'A1:A4';
  const files = unzipSync(await book.xlsx.writeBuffer());
  const xml = strFromU8(files[sheetPath]);
  assert.ok(xml.includes('<autoFilter ref="A1:A4"/>'));
  files[sheetPath] = strToU8(
    xml.replace(
      '<autoFilter ref="A1:A4"/>',
      () =>
        '<autoFilter ref="A1:A4"><filterColumn colId="0">' +
        custom +
        '</filterColumn></autoFilter>',
    ),
  );
  return zipSync(files);
}
const part = async (book, path) => strFromU8(unzipSync(await book.xlsx.writeBuffer())[path]);

test('worksheet custom comparisons survive model and XML transfers with exact operands', async () => {
  const bytes = await fixture();
  const book = await new Workbook().xlsx.load(bytes);
  const copy = new Workbook();
  copy.model = book.model;
  const sheet = copy.getWorksheet();
  assert.deepEqual(sheet.model.autoFilterCriteria.columns[0].customFilters, range);
  assert.ok((await part(copy, sheetPath)).includes(conditions));
  for (const operator of operators) {
    const model = sheet.model;
    model.autoFilterCriteria.columns[0].customFilters = {
      and: false,
      rules: [{ operator, value: '1.00' }],
    };
    sheet.model = model;
    const loaded = (await new Workbook().xlsx.load(await copy.xlsx.writeBuffer())).getWorksheet();
    assert.deepEqual(loaded.model.autoFilterCriteria, model.autoFilterCriteria);
    assert.equal(loaded.getRow(3).hidden, true);
  }
  const skipped = await new Workbook().xlsx.load(bytes, { ignoreNodes: ['autoFilter'] });
  assert.equal(skipped.getWorksheet().autoFilter, undefined);
  assert.equal(skipped.getWorksheet().getRow(3).hidden, true);
});

test('custom table comparisons retain wildcards, omitted equality, grid edits and relative offsets', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  const table = sheet.addTable({
    name: 'Teams',
    ref: 'A1',
    columns: [{ name: 'Team', filterButton: true, customFilters: structuredClone(pattern) }],
    rows: [['Sales'], ['HR']],
  });
  let xml = await part(book, tablePath);
  assert.match(
    xml,
    /<customFilters><customFilter val="S\*"\/><customFilter operator="equal" val="R&amp;~\? _x005F_x0041_"\/>/,
  );
  const restored = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const data = restored.getWorksheet();
  const draft = data.getTable('Teams');
  const field = draft.getColumn(0);
  assert.deepEqual(field.customFilters, pattern);
  data.getCell('A3').value = 'Marketing';
  field.customFilters.rules[0].value = 'M*';
  assert.match(await part(restored, tablePath), /val="S\*"/);
  draft.commit();
  assert.equal(data.getCell('A3').value, 'Marketing');
  assert.match(await part(restored, tablePath), /val="M\*"/);
  draft.addColumn({ name: 'ID' }, [1, 2], 0);
  draft.commit();
  xml = await part(restored, tablePath);
  assert.match(xml, /<filterColumn colId="1" hiddenButton="0"><customFilters>/);
  assert.deepEqual(table.getColumn(0).customFilters, pattern);
});

test('invalid predicates are skipped on import and cannot replace a committed table', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Original');
  const item = '<customFilter val="a"/>';
  for (const xml of [
    '<customFilters/>',
    '<customFilters and="yes">' + item + '</customFilters>',
    '<customFilters>' + item.repeat(3) + '</customFilters>',
    '<customFilters><customFilter operator="bogus" val="x"/></customFilters>',
    '<customFilters><customFilter/></customFilters>',
    '<customFilters><customFilter val="x"><nested/></customFilter></customFilters>',
    '<customFilters><customFilter xmlns="urn:other" val="x"/></customFilters>',
    conditions + conditions,
    conditions + '<filters/>',
  ]) {
    const copy = (await new Workbook().xlsx.load(await fixture(xml))).getWorksheet();
    assert.equal(copy.autoFilter, 'A1:A4', xml);
    assert.equal(copy.getRow(3).hidden, true);
    assert.deepEqual(copy.model.autoFilterCriteria.columns, [], xml);
  }
  const table = sheet.addTable({
    name: 'Test',
    ref: 'A1',
    columns: [{ name: 'Qty', customFilters: range }],
    rows: [[7]],
  });
  const field = table.getColumn(0);
  for (const invalid of [
    { rules: [] },
    { rules: [{ value: 1 }] },
    { rules: [{ operator: 'bad', value: '1' }] },
    { ...range, and: 0 },
  ]) {
    field.customFilters = invalid;
    assert.throws(() => table.commit());
  }
  field.customFilters = range;
  field.filters = { values: ['a'] };
  assert.throws(() => table.commit());
  assert.ok((await part(book, tablePath)).includes(conditions));
});

test('predicate snapshots are isolated and conflicting worksheet model data rolls back', async () => {
  const book = await new Workbook().xlsx.load(await fixture());
  const sheet = book.getWorksheet();
  const snapshot = sheet.model;
  const field = snapshot.autoFilterCriteria.columns[0];
  field.customFilters.rules[0].value = '02';
  assert.ok((await part(book, sheetPath)).includes(conditions));
  sheet.model = snapshot;
  field.customFilters.rules[0].value = '03';
  assert.match(await part(book, sheetPath), /val="02"/);
  field.filters = { values: ['03'] };
  assert.throws(() => {
    sheet.model = snapshot;
  }, RangeError);
  assert.match(await part(book, sheetPath), /val="02"/);
});
