import assert from 'node:assert/strict';
import { test } from 'node:test';
import { PassThrough } from 'node:stream';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const header = ['Region', 'Item', 'Volume', 'Month'];
const rows = [
  ['East', 'Apple', 9000, 'July'],
  ['West', 'Pear', 5000, 'August'],
  ['North', 'Apple', 7000, 'July'],
];
function setup(data = 'Data') {
  const book = new Workbook(),
    source = book.addWorksheet(data),
    report = book.addWorksheet('Report');
  source.addRows([header, ...rows]);
  return { book, source, report };
}
const volume = { field: 'Volume' };
const options = (extra) => ({
  ref: 'A3',
  source: 'Data!A1:D4',
  rows: ['Region'],
  values: [volume],
  ...extra,
});
const files = async (book, settings) =>
  Object.fromEntries(
    Object.entries(unzipSync(await book.xlsx.writeBuffer(settings))).map(([name, bytes]) => [
      name,
      strFromU8(bytes),
    ]),
  );
const load = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
const names = (parts, folder) => Object.keys(parts).filter((name) => name.startsWith(folder));
const table = (parts, n = 1) => parts[`xl/pivotTables/pivotTable${n}.xml`];
const cache = (parts, n = 1) => parts[`xl/pivotCache/pivotCacheDefinition${n}.xml`];

test('a pivot table is written without calculated cells', async () => {
  const { book, report } = setup();
  const added = report.addPivotTable(options());
  assert.equal(added.name, 'PivotTable1');
  assert.equal(added.values[0].name, 'Sum of Volume');
  assert.deepEqual(report.getPivotTables(), [added]);
  const parts = await files(book);
  assert.match(table(parts), /<pivotTableDefinition [^>]*name="PivotTable1" cacheId="1"/);
  assert.match(
    table(parts),
    /<location ref="A3" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"\/>/,
  );
  assert.match(
    table(parts),
    /<dataField name="Sum of Volume" fld="2" baseField="0" baseItem="0"\/>/,
  );
  assert.match(cache(parts), /saveData="0" refreshOnLoad="1"[^>]*recordCount="3"/);
  assert.match(cache(parts), /<worksheetSource ref="A1:D4" sheet="Data"\/>/);
  assert.match(cache(parts), /<cacheField name="Region" numFmtId="0"><sharedItems\/>/);
  assert.match(
    parts['xl/workbook.xml'],
    /<pivotCaches><pivotCache cacheId="1" r:id="pivotCache1"\/>/,
  );
  assert.match(parts['xl/worksheets/_rels/sheet2.xml.rels'], /pivotTables\/pivotTable1\.xml/);
  assert.match(parts['[Content_Types].xml'], /pivotCacheDefinition\+xml/);
  assert.match(parts['xl/worksheets/sheet2.xml'], /<sheetData\/>|<sheetData><\/sheetData>/);
  assert.equal(names(parts, 'xl/pivotCache/pivotCacheRecords').length, 0);
});

test('equal sources share one cache', async () => {
  const { book, source, report } = setup('Sales Data');
  source.addTable({
    name: 'SalesTable',
    ref: 'F1',
    columns: header.map((name) => ({ name })),
    rows,
  });
  report.addPivotTable(options({ source: "'Sales Data'!A1:D4" }));
  report.addPivotTable(options({ source: "'sales data'!$A$1:$D$4", ref: 'E3' }));
  report.addPivotTable(options({ source: { table: 'salestable' }, ref: 'I3' }));
  source.addPivotTable(options({ source: { table: 'SalesTable' }, ref: 'M3', rows: ['Item'] }));
  const parts = await files(book);
  assert.equal(names(parts, 'xl/pivotCache/pivotCacheDefinition').length, 2);
  const ids = [1, 2, 3, 4].map((n) => / cacheId="(\d+)"/.exec(table(parts, n))[1]);
  assert.equal(new Set(ids).size, 2);
  assert.match(cache(parts, 1) + cache(parts, 2), /<worksheetSource name="SalesTable"\/>/);
  assert.match(cache(parts, 1) + cache(parts, 2), /sheet="Sales Data"/);
});

test('each switch drops the totals that it names', async () => {
  const written = async (extra) => {
    const { book, report } = setup();
    report.addPivotTable(options({ columns: ['Month'], ...extra }));
    return table(await files(book));
  };
  // The file names the totals by the direction in which they add up. LibreOffice
  // leaves out the column at the right for colGrandTotals.
  const right = await written({ rowGrandTotals: false });
  assert.match(right, / colGrandTotals="0"/);
  assert.doesNotMatch(right, / rowGrandTotals|<colItems/);
  const bottom = await written({ columnGrandTotals: false });
  assert.match(bottom, / rowGrandTotals="0"/);
  assert.doesNotMatch(bottom, / colGrandTotals|<rowItems/);
});

test('every setting reaches the file', async () => {
  const { book, report } = setup();
  report.addPivotTable({
    name: 'My <Pivot>',
    ref: 'B5',
    source: 'Data!A1:D4',
    rows: ['region', 'Item'],
    filters: ['Month'],
    values: [
      { field: 'Volume', numFmt: '#,##0.0' },
      { field: 'volume', function: 'countNumbers', name: 'How many' },
      { field: 'Volume' },
      { field: 'Item', function: 'count' },
    ],
    layout: 'tabular',
    style: null,
    rowGrandTotals: false,
    columnGrandTotals: false,
  });
  const xml = table(await files(book));
  assert.match(xml, /name="My &lt;Pivot&gt;"/);
  assert.match(xml, /compact="0" compactData="0"/);
  assert.match(xml, /rowGrandTotals="0"/);
  assert.match(xml, /colGrandTotals="0"/);
  assert.match(
    xml,
    /<location ref="B5" firstHeaderRow="1" firstDataRow="2" firstDataCol="2" rowPageCount="1" colPageCount="1"\/>/,
  );
  assert.match(xml, /<pivotField axis="axisPage" compact="0" outline="0" showAll="0">/);
  assert.match(xml, /<pageField fld="3" hier="-1"\/>/);
  assert.match(xml, /<colFields count="1"><field x="-2"\/><\/colFields>/);
  assert.deepEqual(
    [...xml.matchAll(/<dataField name="([^"]*)" fld="(\d)"(?: subtotal="(\w+)")?/g)].map((m) =>
      m.slice(1),
    ),
    [
      ['Sum of Volume', '2', undefined],
      ['How many', '2', 'countNums'],
      ['Sum of Volume2', '2', undefined],
      ['Count of Item', '1', 'count'],
    ],
  );
  assert.match(xml, /numFmtId="[1-9]\d*"/);
  assert.match(xml, /<pivotTableStyleInfo showRowHeaders="1"/);
  assert.doesNotMatch(table(await files(book, { useStyles: false })), /numFmtId/);
});

test('wrong options throw before anything changes', () => {
  const { book, source, report } = setup();
  report.addPivotTable(options({ name: 'First', ref: 'A10' }));
  report.mergeCells('H3:I3');
  report.addTable({ name: 'T', ref: 'K3', columns: [{ name: 'a' }], rows: [['x']] });
  const cases = [
    [{ extra: 1 }, TypeError],
    [{ ref: 'A3:B4' }, RangeError],
    [{ ref: undefined }, TypeError],
    [{ source: 'A1:D4' }, RangeError],
    [{ source: 'Data!A1:D1' }, /data row/],
    [{ source: { name: 'T' } }, TypeError],
    [{ rows: 'Region' }, TypeError],
    [{ rows: [''] }, RangeError],
    [{ rows: ['Region'], columns: ['region'] }, /only one/],
    [{ rows: [], values: [] }, /at least one field/],
    [{ values: [{ field: 'Volume', function: 'median' }] }, RangeError],
    [{ values: [{ field: 'Volume', title: 'x' }] }, TypeError],
    [{ values: [{ field: 'Volume', name: 'VOLUME' }] }, /field name/],
    [{ values: [{ field: 'Volume', name: 'region' }] }, /field name/],
    [
      {
        values: [
          { field: 'Volume', name: 'Total' },
          { field: 'Volume', name: 'total' },
        ],
      },
      /more than once/,
    ],
    [{ layout: 'wide' }, RangeError],
    [{ style: 'TableStyleLight1' }, RangeError],
    [{ rowGrandTotals: 'yes' }, TypeError],
    [{ name: 'first', ref: 'E3' }, /already/],
    [{ ref: 'A2', filters: ['Month'] }, /no room/i],
    [{ ref: 'A11' }, /overlaps/i],
    [{ ref: 'H3' }, /overlaps/i],
    [{ ref: 'J3' }, /overlaps/i],
    [{ ref: 'XFD1' }, RangeError],
  ];
  for (const [extra, error] of cases)
    assert.throws(() => report.addPivotTable(options(extra)), error, JSON.stringify(extra));
  assert.throws(() => source.addPivotTable(options({ ref: 'D4' })), /overlaps/i);
  assert.equal(report.getPivotTables().length, 1);
  assert.equal(source.getPivotTables().length, 0);
  assert.equal(book.worksheets.length, 2);
});

test('the source is checked at save', async () => {
  const fails = async (change, extra, message) => {
    const made = setup();
    made.report.addPivotTable(options(extra));
    change(made);
    await assert.rejects(made.book.xlsx.writeBuffer(), message);
  };
  await fails((m) => (m.source.getCell('B1').value = null), {}, /Data!B1/);
  await fails((m) => (m.source.getCell('B1').value = 'region'), {}, /Data!B1/);
  await fails(() => {}, { rows: ['City'] }, /City/);
  await fails(() => {}, { source: 'Gone!A1:D4' }, /Gone/);
  await fails(() => {}, { source: { table: 'Gone' } }, /Gone/);
  await fails(() => {}, { values: [{ field: 'Volume', name: 'Month' }] }, /field name/);
  await fails((m) => m.report.mergeCells('A3:B3'), {}, /overlaps/i);
  await fails(
    (m) => m.source.addTable({ name: 'E', ref: 'H1', columns: [{ name: 'a' }], rows: [] }),
    { source: { table: 'E' }, rows: ['a'], values: [] },
    /data row/,
  );
});

// Excel sees an empty cell there and refuses the table. LibreOffice leaves the field out.
test('a header that is covered by a merged cell is refused at save', async () => {
  const grouped = (region) => {
    const book = new Workbook();
    const data = book.addWorksheet('Data');
    data.columns = [
      region,
      { header: 'Sales', children: [{ header: 'Volume' }, { header: 'Price' }] },
    ];
    data.addRow(['East', 10, 2]);
    const report = book.addWorksheet('Report');
    report.addPivotTable({ ref: 'A3', source: 'Data!A2:C3', rows: ['Region'], values: [volume] });
    return book;
  };
  await assert.rejects(grouped({ header: 'Region' }).xlsx.writeBuffer(), {
    message: 'Expected a header text in Data!A2, which is covered by a merged cell',
  });
  const parts = await files(grouped({ header: '', children: [{ header: 'Region' }] }));
  assert.match(cache(parts), /<cacheField name="Region" /);
});

test('loaded pivot tables are listed and can be removed', async () => {
  const { book, report } = setup();
  report.addPivotTable(
    options({
      name: 'Kept',
      ref: 'A5',
      columns: ['Item'],
      filters: ['Month'],
      values: [{ field: 'Volume', function: 'average', name: 'Mean', numFmt: '0.0" t"' }],
    }),
  );
  report.addPivotTable(options({ ref: 'F3' }));
  const copy = await load(book),
    sheet = copy.getWorksheet('Report');
  const [first, second] = sheet.getPivotTables();
  assert.deepEqual(first, {
    name: 'Kept',
    ref: 'A5',
    source: 'Data!A1:D4',
    rows: ['Region'],
    columns: ['Item'],
    filters: ['Month'],
    values: [{ field: 'Volume', function: 'average', name: 'Mean', numFmt: '0.0" t"' }],
    loaded: true,
  });
  assert.equal(second.name, 'PivotTable1');
  assert.throws(() => sheet.addPivotTable(options({ name: 'kept', ref: 'J3' })), /already/);
  assert.throws(() => sheet.addPivotTable(options({ ref: 'F3' })), /overlaps/i);
  assert.equal(sheet.addPivotTable(options({ ref: 'J3' })).name, 'PivotTable2');
  assert.equal(sheet.removePivotTable(first), true);
  assert.equal(sheet.removePivotTable(first), false);
  assert.throws(() => sheet.removePivotTable({ name: 'Kept' }), TypeError);
  const parts = await files(copy);
  assert.equal(names(parts, 'xl/pivotTables/pivotTable').length, 2);
  assert.equal((await load(copy)).getWorksheet('Report').getPivotTables().length, 2);
  for (const pivot of sheet.getPivotTables()) assert.equal(sheet.removePivotTable(pivot), true);
  assert.equal(names(await files(copy), 'xl/pivot').length, 0);
});

test('models carry new and loaded pivot tables', async () => {
  const { book, report } = setup();
  report.addPivotTable(options({ style: null }));
  assert.equal(report.model.pivotTables.length, 1);
  assert.equal(book.getWorksheet('Data').model.pivotTables, undefined);
  const clone = new Workbook();
  clone.model = book.model;
  assert.deepEqual(clone.getWorksheet('Report').getPivotTables(), report.getPivotTables());
  assert.equal(table(await files(clone)), table(await files(book)));

  const loaded = await load(book),
    again = new Workbook();
  again.model = loaded.model;
  assert.deepEqual(
    again.getWorksheet('Report').getPivotTables(),
    loaded.getWorksheet('Report').getPivotTables(),
  );
  const target = setup().report;
  target.model = report.model;
  assert.equal(target.getPivotTables().length, 1);
  const bad = report.model;
  bad.pivotTables = [{ ...bad.pivotTables[0], layout: 'wide' }];
  assert.throws(() => (target.model = bad), RangeError);
  assert.equal(target.getPivotTables()[0].layout, 'compact');
});

test('new and loaded pivot tables never share a cache ID', async () => {
  const { book, report } = setup();
  report.addPivotTable(options());
  const copy = await load(book),
    sheet = copy.getWorksheet('Report');
  sheet.addPivotTable(options({ ref: 'F3', source: 'Data!A1:C4' }));
  const parts = await files(copy);
  const ids = [...parts['xl/workbook.xml'].matchAll(/cacheId="(\d+)"/g)].map((m) => m[1]);
  assert.equal(new Set(ids).size, 2);
});

test('a streaming worksheet has no pivot tables', async () => {
  const out = new PassThrough();
  out.resume();
  const book = new stream.xlsx.WorkbookWriter({ stream: out });
  const sheet = book.addWorksheet('Report');
  assert.throws(() => sheet.addPivotTable(options()), /streaming/);
  book.abort();
});
