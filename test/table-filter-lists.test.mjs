import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/tables/table1.xml';
const list = '<filters blank="1"><filter val="Sales"/><filter val="R&amp;D"/></filters>';
const expected = { blank: true, values: ['Sales', 'R&D'] };

function create(filters) {
  const book = new Workbook();
  const sheet = book.addWorksheet('Regions');
  const table = sheet.addTable({
    name: 'Staff',
    ref: 'B2',
    totalsRow: true,
    columns: [
      { name: 'Team', filterButton: true, filters },
      { name: 'USD', totalsRowFunction: 'sum', totalsRowResult: 9 },
    ],
    rows: [
      ['Sales', 2],
      ['HR', 3],
      ['R&D', 4],
    ],
  });
  sheet.getRow(4).hidden = true;
  return { book, sheet, table };
}

async function fixture(content = list) {
  const files = unzipSync(await create().book.xlsx.writeBuffer());
  const xml = strFromU8(files[path]);
  const marker = '<filterColumn colId="0" hiddenButton="0"/>';
  assert.ok(xml.includes(marker));
  files[path] = strToU8(
    xml.replace(
      marker,
      () => '<filterColumn colId="0" hiddenButton="0">' + content + '</filterColumn>',
    ),
  );
  return zipSync(files);
}
async function tableXml(book) {
  return strFromU8(unzipSync(await book.xlsx.writeBuffer())[path]);
}
test('table filter choices move with their field and use committed column offsets', async () => {
  const book = await new Workbook().xlsx.load(await fixture());
  const sheet = book.getWorksheet(),
    table = sheet.getTable('Staff');
  const team = table.getColumn(0);
  assert.deepEqual(team.filters, expected);
  assert.equal(team.filterButton, true);
  assert.equal(table.getColumn(1).filterButton, false);
  table.addColumn({ name: 'ID' }, [1, 2, 3], 0);
  team.filterButton = false;
  assert.ok((await tableXml(book)).includes('<filterColumn colId="0" hiddenButton="1">' + list));
  table.commit();
  const xml = await tableXml(book);
  assert.match(xml, /<autoFilter ref="B2:D5">/);
  assert.ok(xml.includes('<filterColumn colId="1" hiddenButton="1">' + list));
  assert.equal(sheet.getCell('D6').result, 9);
  assert.equal(sheet.getRow(4).hidden, true);
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const restored = saved.getWorksheet().getTable('Staff');
  assert.deepEqual(restored.getColumn(1).filters, expected);
  restored.removeColumns(0);
  restored.commit();
  assert.ok((await tableXml(saved)).includes('<filterColumn colId="0" hiddenButton="1">' + list));
  restored.removeColumns(0);
  restored.commit();
  assert.doesNotMatch(await tableXml(saved), /<filters/);
});

test('filter-only changes preserve grid edits, snapshot choices and validate before commit', async () => {
  const supplied = structuredClone(expected);
  const { book, sheet, table } = create(supplied);
  supplied.values.length = 0;
  const field = table.getColumn(0);
  assert.deepEqual(field.filters, expected);
  sheet.getCell('C3').value = 22;
  field.filters.values[0] = 'North';
  field.filters.blank = false;
  assert.ok((await tableXml(book)).includes(list));
  table.commit();
  assert.equal(sheet.getCell('C3').value, 22);
  assert.match(await tableXml(book), /<filters blank="0"><filter val="North"\/>/);
  const copy = new Workbook();
  copy.model = book.model;
  assert.deepEqual(copy.getWorksheet().getTable('Staff').getColumn(0).filters, field.filters);
  for (const bad of [{ values: [0] }, { values: 'Sales' }, { blank: 'yes', values: [] }, null]) {
    field.filters = bad;
    assert.throws(() => table.commit());
    assert.match(await tableXml(book), /val="North"/);
    assert.equal(sheet.getCell('C3').value, 22);
  }
  field.filters = { blank: true, values: [] };
  table.commit();
  assert.match(await tableXml(book), /<filters blank="1"><\/filters>/);
  field.filters = undefined;
  table.commit();
  assert.doesNotMatch(await tableXml(book), /<filters/);
});
test('invalid list elements and table filter offsets are skipped without losing the table', async () => {
  const skipped = async (bytes) => {
    const sheet = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    const table = sheet.getTable('Staff');
    assert.deepEqual(
      [0, 1].map((i) => table.getColumn(i).filters ?? table.getColumn(i).customFilters),
      [undefined, undefined],
    );
    assert.equal(table.getColumn(1).totalsRowFunction, 'sum');
    assert.equal(sheet.getRow(4).hidden, true);
  };
  for (const body of [
    '<filters blank="x"/>',
    '<filters><filter/></filters>',
    '<customFilters/>',
    list + list,
    '<filters xmlns="urn:other"/>',
  ]) {
    await skipped(await fixture(body));
  }
  const files = unzipSync(await fixture());
  const xml = strFromU8(files[path]);
  for (const id of ['2', '-1', 'x']) {
    files[path] = strToU8(xml.replace('colId="0"', 'colId="' + id + '"'));
    await skipped(zipSync(files));
  }
});

test('a table commit reads mutable list values only once before validating the snapshot', async () => {
  const { book, table } = create();
  let calls = 0;
  const values = [];
  Object.defineProperty(values, 0, {
    enumerable: true,
    get: () => (++calls === 1 ? 'R&D' : 'wrong'),
  });
  table.getColumn(0).filters = { values };
  table.commit();
  assert.equal(calls, 1);
  assert.match(await tableXml(book), /val="R&amp;D"/);
});
