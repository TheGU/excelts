import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import ExcelTS, { Workbook } from 'excelts';
import { datedReport, editedReport, report, snapshot } from './fixture.mjs';

const prefix = process.argv[2];
if (!prefix) throw new Error('Usage: node test/compare.mjs <isolated npm prefix>');
const reference = createRequire(resolve(prefix, 'package.json'));
assert.equal(reference('exceljs/package.json').version, '4.4.0');
const ExcelJS = reference('exceljs');

const expected = report(ExcelJS.Workbook);
const actual = report(Workbook);
assert.deepEqual(snapshot(actual), snapshot(expected));
const reopened = new ExcelJS.Workbook();
await reopened.xlsx.load(await actual.xlsx.writeBuffer());
assert.deepEqual(snapshot(reopened), snapshot(expected));
for (const col of [1, 2]) {
  assert.equal(
    reopened.getWorksheet(1).getColumn(col).width,
    expected.getWorksheet(1).getColumn(col).width,
  );
}
console.log('ExcelJS 4.4.0 model and XLSX readback match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source();
  const sheet = book.addWorksheet('Coordinates');
  assert.equal(sheet.findCell('2', '3'), undefined);
  assert.equal(sheet.rowCount, 0);
  sheet.getCell('2', '3').value = 'stored';
  const copy = await new Reader().xlsx.load(await book.xlsx.writeBuffer());
  for (const tab of [sheet, copy.getWorksheet()]) {
    const cell = tab.getCell('$C$2');
    assert.equal(cell.value, 'stored');
    assert.equal(tab.getCell('$C$2', undefined), cell);
    assert.throws(() => tab.getCell(2));
    assert.throws(() => tab.getCell(2, undefined));
    for (const [row, col] of [
      ['2', 3],
      [2, '3'],
      ['2', '3'],
    ]) {
      assert.equal(tab.getCell(row, col), cell);
      assert.equal(tab.findCell(row, col), cell);
    }
  }
}
console.log('ExcelJS two-coordinate string lookups match across both readers');

function describeEdits(book) {
  const sheet = book.getWorksheet('Edited');
  const tabs = [];
  book.eachSheet((tab, id) => tabs.push([tab.name, id]));
  const rows = [];
  sheet.eachRow({ includeEmpty: true }, (row, number) => {
    const cells = [];
    row.eachCell({ includeEmpty: true }, (cell, col) => cells.push([col, cell.value]));
    rows.push([number, row.cellCount, row.actualCellCount, cells]);
  });
  return {
    firstById: book.getWorksheet().name,
    tabs,
    rows,
    populated: sheet.actualRowCount,
    columns: [1, 'A', 'B', 'name'].map((key) => {
      const col = sheet.getColumn(key);
      return [col.number, col.letter, col.key, col.width];
    }),
  };
}

const edited = editedReport(Workbook);
const original = editedReport(ExcelJS.Workbook);
assert.deepEqual(describeEdits(edited), describeEdits(original));
const loaded = new ExcelJS.Workbook();
await loaded.xlsx.load(await edited.xlsx.writeBuffer());
assert.deepEqual(snapshot(loaded), snapshot(original));
assert.equal(loaded.getWorksheet('Edited').getColumn(1).width, 23);
assert.equal(loaded.getWorksheet('Edited').getColumn(2).width, 14);
console.log('ExcelJS column, range, replacement, iteration and removal workflows match');

for (const use1904 of [false, true]) {
  const book = datedReport(Workbook, use1904);
  const reference = datedReport(ExcelJS.Workbook, use1904);
  const read = await new ExcelJS.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(Boolean(read.properties.date1904), use1904);
  assert.deepEqual(snapshot(read), snapshot(reference));
  for (const address of ['A1', 'B1', 'C1']) {
    assert.equal(
      read.getWorksheet().getCell(address).numFmt,
      reference.getWorksheet().getCell(address).numFmt,
    );
  }
}
console.log('ExcelJS date systems and formats match for modern dates');

import { orderReport } from '../examples/report.mjs';
const formatted = await new ExcelJS.Workbook().xlsx.load(await orderReport().xlsx.writeBuffer());
const orders = formatted.getWorksheet('Orders');
assert.equal(orders.getCell('E1').master.address, 'A1');
assert.equal(orders.getCell('A1').font.bold, true);
assert.equal(orders.getCell('A4').fill.fgColor.argb, 'FF087468');
assert.equal(orders.getCell('E10').formula, 'SUM(E5:E9)');
assert.equal(orders.getCell('E10').result, 641.75);
assert.equal(orders.getCell('A12').hyperlink, 'https://github.com/TheGU/excelts');
assert.equal(orders.views[0].ySplit, 4);
console.log('ExcelJS formatted report readback passed');

for (const original of [
  expected,
  editedReport(ExcelJS.Workbook),
  datedReport(ExcelJS.Workbook, false),
  datedReport(ExcelJS.Workbook, true),
]) {
  const imported = await new Workbook().xlsx.load(await original.xlsx.writeBuffer());
  assert.deepEqual(snapshot(imported), snapshot(original));
  const roundTrip = await new ExcelJS.Workbook().xlsx.load(await imported.xlsx.writeBuffer());
  assert.deepEqual(snapshot(roundTrip), snapshot(original));
}
console.log('ExcelJS to ExcelTS to ExcelJS model round trips passed');

for (const group of [
  'ValueType',
  'ErrorValue',
  'FormulaType',
  'DocumentType',
  'RelationshipType',
  'ReadingOrder',
]) {
  for (const [name, value] of Object.entries(ExcelJS[group]))
    assert.equal(ExcelTS[group][name], value);
}
function valueReport(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Values');
  sheet.addRows([
    [null, 0, 'text', false, { error: '#N/A' }, { formula: '1+2', result: 3 }],
    [
      {
        richText: [
          { text: 'Times ', font: { bold: true, color: { argb: 'FF010203' } } },
          { text: 'two' },
        ],
      },
      { formula: '1/0', result: { error: '#DIV/0!' } },
    ],
  ]);
  return book;
}
function describeValues(book) {
  const sheet = book.getWorksheet();
  return ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'A2'].map((address) => {
    const c = sheet.getCell(address);
    return [
      c.type,
      c.effectiveType,
      c.text,
      c.toString(),
      c.$col$row,
      c.formulaType,
      c.isHyperlink,
    ];
  });
}
const primary = valueReport(ExcelTS),
  external = valueReport(ExcelJS);
assert.deepEqual(describeValues(primary), describeValues(external));
for (const [writer, Reader] of [
  [primary, ExcelJS],
  [external, ExcelTS],
]) {
  const copy = await new Reader.Workbook().xlsx.load(await writer.xlsx.writeBuffer());
  assert.deepEqual(describeValues(copy), describeValues(external));
  assert.equal(copy.getWorksheet().getCell('A2').value.richText[0].font.color.argb, 'FF010203');
  assert.deepEqual(copy.getWorksheet().getCell('B2').result, { error: '#DIV/0!' });
}
function grid(Library) {
  const sheet = new Library.Workbook().addWorksheet();
  sheet.getCell('C3').value = 5;
  sheet.addRows([['A', , 7], ['B']]);
  const d = sheet.dimensions;
  return [
    sheet.getSheetValues(),
    sheet.actualColumnCount,
    sheet.columnCount,
    sheet.lastRow.number,
    sheet.lastColumn.letter,
    sheet.hasMerges,
    sheet.findRows(1, 10).map((r) => r.number),
    sheet.findCell('C3').value,
    d.tl,
    d.br,
    d.$range,
    d.shortRange,
    d.$shortRange,
    d.count,
    d.contains('B4'),
    d.containsEx({ row: 7, col: 1 }),
    d.toString(),
  ];
}
assert.deepEqual(grid(ExcelTS), grid(ExcelJS));
console.log(
  'ExcelJS cell types, rich text, errors and sparse grid helpers match the comparison fixtures',
);

// The ExcelJS declarations promise scalars here, even on new empty objects.
// Pin actual defaults separately from the consumer assignment inventory.
async function scalarDefaults(lib) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet();
  const row = sheet.getRow(3);
  const cell = row.getCell(2);
  assert.deepEqual([cell.col, cell.row], [2, 3]);
  assert.deepEqual(
    [cell.name, cell.formula, cell.hyperlink, cell.numFmt],
    Array(4).fill(undefined),
  );
  assert.deepEqual(
    [row.height, row.numFmt, sheet.dimensions.sheetName],
    [undefined, undefined, undefined],
  );
  assert.equal(row.dimensions, null);
  cell.value = 0;
  assert.deepEqual(row.dimensions, { min: 2, max: 2 });
  const writer = new lib.stream.xlsx.WorkbookWriter();
  const reader = new lib.stream.xlsx.WorkbookReader('unused.xlsx');
  const keys = [
    'category',
    'company',
    'creator',
    'description',
    'keywords',
    'lastModifiedBy',
    'manager',
    'subject',
    'title',
  ];
  const defaults = [book, writer, reader].map((object) =>
    Object.fromEntries(
      keys.filter((key) => object[key] !== undefined).map((key) => [key, object[key]]),
    ),
  );
  writer.addWorksheet().addRow(['x']).commit();
  await writer.commit();
  return defaults;
}
const referenceDefaults = await scalarDefaults(ExcelJS);
assert.deepEqual(referenceDefaults, [
  { category: '', company: '', description: '', keywords: '', manager: '', subject: '', title: '' },
  { creator: 'ExcelJS', lastModifiedBy: 'ExcelJS' },
  {},
]);
assert.deepEqual(await scalarDefaults(ExcelTS), referenceDefaults);
console.log('Verified matching runtime defaults for 37 scalar declaration gaps');

// ExcelJS declares some computed coordinates writable. Test strict-mode writes
// against each runtime rather than relying on declaration modifiers.
async function scalarWrites(lib) {
  const book = new lib.Workbook();
  const sheet = book.addWorksheet('Source');
  const cell = sheet.getCell('B3');
  cell.value = 1;
  const area = sheet.dimensions;
  for (const [target, keys] of [
    [cell, ['address', 'col', 'row', '$col$row']],
    [area, ['tl', '$t$l', 'br', '$b$r', 'range', '$range', 'shortRange', '$shortRange', 'count']],
  ])
    for (const key of keys) {
      const value = target[key];
      assert.throws(
        () => {
          target[key] = key === 'count' ? 2 : 'A1';
        },
        TypeError,
        key,
      );
      assert.equal(target[key], value);
    }
  assert.equal(cell.sheetName, undefined);
  cell.sheetName = 'Label';
  assert.equal(cell.sheetName, 'Label');
  assert.equal(cell.fullAddress.sheetName, 'Source');
  cell.name = 'Report';
  for (const axis of [sheet.getRow(3), sheet.getColumn(2)]) {
    axis.outlineLevel = 2;
    axis.outlineLevel = undefined;
    assert.equal(axis.outlineLevel, 0);
    assert.equal(axis.collapsed, false);
  }
  const bytes = await book.xlsx.writeBuffer();
  for (const reader of [ExcelJS, ExcelTS]) {
    const copy = (await new reader.Workbook().xlsx.load(bytes)).getWorksheet();
    const restored = copy.getCell('B3');
    assert.equal(restored.sheetName, undefined);
    assert.equal(restored.fullAddress.sheetName, 'Source');
    assert.equal(restored.name, 'Report');
    assert.equal(copy.getRow(3).outlineLevel, 0);
    assert.equal(copy.getColumn(2).outlineLevel, 0);
  }
}
for (const lib of [ExcelJS, ExcelTS]) await scalarWrites(lib);
console.log(
  'Verified 13 read-only coordinates, optional sheet labels and outline resets in both libraries',
);

async function metadataCase(lib, streaming, input) {
  const book = streaming
    ? new lib.stream.xlsx.WorkbookWriter(input)
    : Object.assign(new lib.Workbook(), input);
  book.addWorksheet('Properties').addRow(['OK']).commit();
  const keys = [
    'category',
    'company',
    'creator',
    'description',
    'keywords',
    'lastModifiedBy',
    'manager',
    'subject',
    'title',
  ];
  if (input.created) keys.push('created', 'modified', 'lastPrinted');
  const snapshot = (object) => Object.fromEntries(keys.map((key) => [key, object[key]]));
  const before = snapshot(book);
  const model = streaming ? undefined : snapshot(book.model);
  const bytes = streaming
    ? (await book.commit(), book.stream.read())
    : await book.xlsx.writeBuffer();
  assert.deepEqual(snapshot(book), before);
  const copies = [];
  for (const reader of [ExcelJS, ExcelTS])
    copies.push(snapshot(await new reader.Workbook().xlsx.load(bytes)));
  assert.deepEqual(copies[0], copies[1]);
  return { before, model, copies };
}
for (const streaming of [false, true])
  for (const input of [
    {},
    { creator: '', lastModifiedBy: '' },
    {
      creator: 'Writer & 李',
      lastModifiedBy: 'Reviewer',
      created: new Date('2024-01-01T01:00:00Z'),
    },
    {
      creator: 'Editor',
      created: new Date('2024-02-03T00:00:00Z'),
      modified: new Date('2024-03-04T01:00:00Z'),
      lastPrinted: new Date('2024-04-05T00:00:00Z'),
    },
  ]) {
    const args = { ...input };
    if (!streaming && input.created && !input.modified) args.modified = input.created;
    assert.deepEqual(
      await metadataCase(ExcelTS, streaming, args),
      await metadataCase(ExcelJS, streaming, args),
    );
  }
console.log('Matched eight document and streaming metadata scenarios in both XLSX readers');

const metadata = {
  creator: 'Ada',
  lastModifiedBy: 'Lin',
  title: 'Q4 <report>',
  subject: 'Orders',
  category: 'Sales',
  description: 'Sheet metadata',
  language: 'th-TH',
  revision: 42,
  contentStatus: 'QA & <Draft>',
  keywords: 'test',
  company: 'Acme',
  manager: 'Editor',
  created: new Date('2022-01-02T12:34:56Z'),
  modified: new Date('2023-01-02T00:00:00Z'),
  lastPrinted: new Date('2023-01-03T00:00:00Z'),
};
function windowReport(Library) {
  const w = Object.assign(new Library.Workbook(), metadata);
  w.views = [
    { x: 10, y: 5, width: 12345, height: 6789, activeTab: 1, firstSheet: 0, visibility: 'visible' },
  ];
  w.addWorksheet('Old').name = 'First';
  w.addWorksheet('Second').addRow([1]);
  w.addWorksheet('Private', { state: 'veryHidden' });
  return w;
}
for (const [writer, reader] of [
  [ExcelJS, ExcelTS],
  [ExcelTS, ExcelJS],
]) {
  const source = windowReport(writer);
  const copy = await new reader.Workbook().xlsx.load(await source.xlsx.writeBuffer());
  for (const [key, value] of Object.entries(metadata)) assert.deepEqual(copy[key], value, key);
  for (const key of ['x', 'y', 'width', 'height', 'firstSheet', 'activeTab'])
    assert.equal(copy.views[0][key], source.views[0][key], key);
  assert.deepEqual(
    copy.worksheets.map((sheet) => [sheet.name, sheet.state]),
    [
      ['First', 'visible'],
      ['Second', 'visible'],
      ['Private', 'veryHidden'],
    ],
  );
  const second = copy.getWorksheet('Second');
  assert.equal(second.getCell('A1').workbook, copy);
  assert.deepEqual(second.getCell('A1').fullAddress, {
    sheetName: 'Second',
    address: 'A1',
    row: 1,
    col: 1,
  });
}
console.log('ExcelJS document properties, workbook windows, cell ownership and tab states match');

function outlined(Library) {
  const book = new Library.Workbook();
  const sheet = book.addWorksheet('Grid', {
    properties: {
      defaultRowHeight: 18,
      defaultColWidth: 14,
      outlineLevelRow: 2,
      outlineLevelCol: 1,
      tabColor: { argb: 'FF123456' },
      outlineProperties: { summaryBelow: false, summaryRight: true },
    },
  });
  sheet.columns = [
    {
      key: 'label',
      header: ['Top', 'Bottom'],
      width: 21,
      hidden: true,
      outlineLevel: 1,
      style: { font: { bold: true } },
    },
    { key: 'score', width: 15 },
  ];
  const column = sheet.getColumn('label');
  column.values = [, , 'replaced', , 'four'];
  column.key = 'updated';
  sheet.getRow(4).hidden = true;
  sheet.getRow(4).outlineLevel = 1;
  sheet.getRow(4).numFmt = '0.00%';
  sheet.getCell('B4').value = 0.5;
  return book;
}
function axes(sheet) {
  const c = sheet.getColumn(1);
  const row = sheet.getRow(4);
  const visits = [];
  c.eachCell((cell, i) => visits.push([i, cell.value]));
  return [
    c.hidden,
    c.outlineLevel,
    c.collapsed,
    c.width,
    c.isCustomWidth,
    c.values,
    visits,
    row.hidden,
    row.outlineLevel,
    row.collapsed,
    row.dimensions,
    row.numFmt,
    sheet.getCell('A1').font.bold,
    sheet.getCell('B4').numFmt,
    sheet.properties.tabColor.argb,
    sheet.properties.defaultRowHeight,
    sheet.properties.outlineLevelRow,
  ];
}
const ourGrid = outlined(ExcelTS),
  theirGrid = outlined(ExcelJS);
assert.deepEqual(axes(ourGrid.getWorksheet()), axes(theirGrid.getWorksheet()));
for (const [source, Destination] of [
  [ourGrid, ExcelJS],
  [theirGrid, ExcelTS],
]) {
  const result = await new Destination.Workbook().xlsx.load(await source.xlsx.writeBuffer());
  assert.deepEqual(axes(result.getWorksheet()), axes(theirGrid.getWorksheet()));
}
console.log('ExcelJS outlines, inherited styles, column iteration and multi-row headers match');

function displayReport(Library) {
  const book = new Library.Workbook();
  const normal = book.addWorksheet('Normal', {
    views: [
      {
        state: 'normal',
        rightToLeft: true,
        showGridLines: false,
        showRowColHeaders: false,
        showRuler: false,
        activeCell: 'C3',
        zoomScale: 120,
        zoomScaleNormal: 90,
        style: 'pageLayout',
      },
    ],
    headerFooter: { differentFirst: true, firstHeader: '&CPrivate', oddFooter: '&LPage &P of &N' },
  });
  normal.autoFilter = { from: 'B2', to: { row: 4, column: 5 } };
  book.addWorksheet('Split', {
    views: [
      {
        state: 'split',
        xSplit: 1250,
        ySplit: 800,
        topLeftCell: 'C7',
        activePane: 'topRight',
        activeCell: 'G2',
      },
    ],
  });
  return book;
}
for (const [source, dest] of [
  [ExcelTS, ExcelJS],
  [ExcelJS, ExcelTS],
]) {
  const original = displayReport(source);
  const copy = await new dest.Workbook().xlsx.load(await original.xlsx.writeBuffer());
  for (const sheet of original.worksheets) {
    const expected = sheet.views[0];
    const actual = copy.getWorksheet(sheet.name).views[0];
    for (const key of Object.keys(expected))
      if (key !== 'workbookViewId') assert.equal(actual[key], expected[key], key);
  }
  const sheet = copy.getWorksheet('Normal');
  assert.equal(sheet.autoFilter, 'B2:E4');
  assert.equal(sheet.headerFooter.firstHeader, '&CPrivate');
  assert.equal(sheet.headerFooter.oddFooter, '&LPage &P of &N');
}
console.log('ExcelJS normal and split views, autofilter, headers and footers match');

for (const [source, dest] of [
  [ExcelTS, ExcelJS],
  [ExcelJS, ExcelTS],
]) {
  const book = new source.Workbook();
  const sheet = book.addWorksheet('Print Report', {
    pageSetup: {
      orientation: 'landscape',
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 2,
      paperSize: 9,
      printArea: 'B2:G15',
      printTitlesRow: '1:2',
      printTitlesColumn: 'A:B',
      showGridLines: true,
      horizontalCentered: true,
    },
  });
  sheet.getRow(6).addPageBreak(2, 9);
  const copy = await new dest.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const result = copy.getWorksheet();
  for (const key of [
    'orientation',
    'fitToPage',
    'fitToWidth',
    'fitToHeight',
    'paperSize',
    'printArea',
    'printTitlesRow',
    'printTitlesColumn',
    'showGridLines',
    'horizontalCentered',
  ]) {
    assert.equal(result.pageSetup[key], sheet.pageSetup[key], key);
  }
}
console.log('ExcelJS page setup, print area and repeat titles match');

const validationRules = [
  {
    type: 'list',
    allowBlank: true,
    formulae: ['"Yes,No"'],
    showInputMessage: true,
    promptTitle: 'Order',
    prompt: 'Choose',
  },
  { type: 'whole', operator: 'between', formulae: [1, 5] },
  { type: 'date', operator: 'greaterThan', formulae: [new Date('2024-01-01Z')] },
  { type: 'custom', formulae: ['LEN(A1)>0'] },
  { type: 'textLength', operator: 'lessThan', formulae: [10] },
  { type: 'decimal', operator: 'equal', formulae: [1.25] },
];
for (const [source, dest] of [
  [ExcelTS, ExcelJS],
  [ExcelJS, ExcelTS],
]) {
  const book = new source.Workbook();
  const sheet = book.addWorksheet('Rules');
  validationRules.forEach((rule, i) => {
    sheet.getCell(1, i + 1).dataValidation = rule;
  });
  sheet.dataValidations.add('B2:B10', validationRules[1]);
  const output = await new dest.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const result = output.getWorksheet();
  validationRules.forEach((rule, i) =>
    assert.deepEqual(result.getCell(1, i + 1).dataValidation, rule),
  );
  assert.deepEqual(result.getCell('B8').dataValidation, validationRules[1]);
}
console.log('ExcelJS list, whole, decimal, date, text length and custom validation rules match');

for (const [source, dest] of [
  [ExcelTS, ExcelJS],
  [ExcelJS, ExcelTS],
]) {
  const book = new source.Workbook();
  const sheet = book.addWorksheet('Input Data');
  sheet.getCell('A1').name = 'TaxRate';
  sheet.getCell('A1').addName('DefaultRate');
  book.definedNames.add("'Input Data'!$B$2:$C$4", 'Totals');
  book.definedNames.add("'Input Data'!D2");
  assert.deepEqual(sheet.getCell('D2').names, ['undefined']);
  const result = await new dest.Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(result.getWorksheet().getCell('A1').names, ['TaxRate', 'DefaultRate']);
  assert.deepEqual(result.getWorksheet().getCell('D2').names, ['undefined']);
  assert.deepEqual(result.definedNames.getRanges('Totals'), {
    name: 'Totals',
    ranges: ["'Input Data'!$B$2:$C$4"],
  });
  assert.deepEqual(result.definedNames.getNames("'Input Data'!B3"), ['Totals']);
}
console.log('ExcelJS workbook names, cell aliases and rectangular ranges match');

import { Readable } from 'node:stream';
for (const [text, options] of [
  ['id,note,flag\r\n001,"two, words",true\r\n\r\n2,"""quote""",false\r\n3,#N/A,2025-01-01', {}],
  ['#skip\n1; 2 ; 3\n4;5;6', { parserOptions: { comment: '#', delimiter: ';', trim: true } }],
  ['009,010\n002,004', { map: (value, index) => (index ? Number(value) : value) }],
]) {
  const ours = new Workbook(),
    upstream = new ExcelJS.Workbook();
  const imported = await ours.csv.read(Readable.from([text]), options);
  const expected = await upstream.csv.read(Readable.from([text]), options);
  assert.deepEqual(imported.getSheetValues(), expected.getSheetValues());
  for (const config of [
    {},
    { includeEmptyRows: false, dateFormat: 'YYYY-MM-DD' },
    {
      formatterOptions: {
        delimiter: ';',
        writeBOM: true,
        includeEndRowDelimiter: true,
        quoteColumns: true,
      },
    },
  ]) {
    assert.equal(
      new TextDecoder().decode(await ours.csv.writeBuffer(config)),
      new TextDecoder().decode(await upstream.csv.writeBuffer(config)),
    );
  }
}
console.log('ExcelJS CSV conversion, sparse rows, maps and quoting match');

for (const Lib of [ExcelJS, ExcelTS]) {
  const book = new Lib.Workbook();
  book.addWorksheet('Records').addRows([
    [1, 'Ada'],
    [2, 'Ben'],
  ]);
  const calls = [];
  for (const transform of [
    function direct(row) {
      calls.push(arguments.length);
      return row;
    },
    function callback(row, done) {
      calls.push(arguments.length);
      queueMicrotask(() => done(null, row));
    },
  ]) {
    const bytes = await book.csv.writeBuffer({ formatterOptions: { transform } });
    assert.equal(new TextDecoder().decode(bytes), '1,Ada\n2,Ben');
  }
  assert.deepEqual(calls, [1, 1, 2, 2]);
}
console.log('ExcelJS CSV direct and callback transform arguments and rows match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source();
  const sheet = book.addWorksheet('Expressions');
  sheet.fillFormula('B2:C3', 'A1+$A1+A$1+$A$1', [
    [1, 2],
    [3, 4],
  ]);
  sheet.fillFormula('D2:E3', 'A1:B2*2', (r, c) => r * 10 + c, 'array');
  book.addWorksheet('A1');
  book.addWorksheet('B2');
  const master = 'SUM(A1:B2!C3,$A:B,$1:2)';
  sheet.fillFormula('F4:G5', master, [1, 2, 3, 4]);
  sheet.addTable({
    name: 'Costs',
    ref: 'L1',
    columns: [{ name: 'Cost [ Q1' }, { name: 'Cost ] Q2' }],
    rows: [[1, 2]],
  });
  const escaped = "SUM(Costs[Cost '[ Q1],C1,Costs[Cost '] Q2],D1)";
  sheet.fillFormula('I4:J5', escaped, [1, 2, 3, 4]);
  sheet.fillFormula('I7:J8', 'SUM(A : B,$D: E,1 :3,$5 : 7,A1 : B2,C:D 2:3)', [1, 2, 3, 4]);
  const copy = await new Reader().xlsx.load(await book.xlsx.writeBuffer());
  for (const target of [sheet, copy.getWorksheet()]) {
    assert.equal(target.getCell('C3').formula, 'B2+$A2+B$1+$A$1');
    assert.equal(target.getCell('C3').result, 4);
    assert.equal(target.getCell('C3').value.sharedFormula, 'B2');
    assert.equal(target.getCell('B2').value.ref, 'B2:C3');
    assert.equal(target.getCell('D2').value.shareType, 'array');
    assert.equal(target.getCell('E3').value, 35);
    assert.equal(target.getCell('F4').formula, master);
    const ours = target === sheet ? Source === Workbook : Reader === Workbook;
    assert.equal(target.getCell('I4').formula, escaped);
    assert.equal(
      target.getCell('J5').formula,
      ours
        ? "SUM(Costs[Cost '[ Q1],D2,Costs[Cost '] Q2],E2)"
        : "SUM(Costs[Cost '[ R2],D2,Costs[Cost '] R3],E2)",
    );
    assert.equal(target.getCell('J5').value.sharedFormula, 'I4');
    assert.equal(target.getCell('J5').result, 4);
    assert.equal(
      target.getCell('J8').formula,
      ours
        ? 'SUM(A : B,$D: E,1 :3,$5 : 7,B2 : C3,D:E 3:4)'
        : 'SUM(A : B,$D: E,1 :3,$5 : 7,B2 : C3,C:D 2:3)',
    );
    const child = target.getCell('G5');
    assert.equal(child.result, 4);
    assert.equal(child.value.sharedFormula, 'F4');
    // The XML group is identical. ExcelJS shifts a sheet name and leaves axes fixed.
    assert.equal(child.formula, ours ? 'SUM(A1:B2!D4,$A:C,$1:3)' : 'SUM(B2:B2!D4,$A:B,$1:2)');
  }
}
console.log('ExcelJS shared and array formula groups and cached results match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Data');
  sheet.getCell('A1').font = { bold: true };
  sheet.getCell('B2').font = { italic: true };
  sheet.mergeCellsWithoutStyle('A1', 'B2', 'Data');
  sheet.getCell('A2').value = 'Title';
  const loaded = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const tab of [sheet, loaded]) {
    assert.equal(tab.getCell('B2').master.address, 'A1');
    assert.equal(tab.getCell('B2').value, 'Title');
    assert.equal(tab.getCell('B2').font.italic, true);
    assert.equal(tab.getCell('A1').font.bold, true);
    tab.unMergeCells([1, 1, 2, 2]);
    assert.equal(tab.getCell('B2').font, undefined);
  }
}
console.log('ExcelJS merges with independent formatting match');

function gridEdits(Implementation) {
  const book = new Implementation();
  const sheet = book.addWorksheet('Data');
  sheet.columns = [
    { key: 'id', width: 11 },
    { key: 'tag', width: 22 },
    { key: 'qty', width: 33 },
  ];
  sheet.addRows([
    [1, 'abc', 2],
    [2, 'def', 4],
    [3, 'ghi', 6],
  ]);
  sheet.getRow(1).height = 16;
  sheet.getCell('B1').font = { bold: true };
  sheet.getCell('B2').numFmt = '0.00';
  sheet.getCell('E1').font = { italic: true };
  book.definedNames.add('Data!B1:B3', 'Items');
  const rows = sheet.insertRows(2, [[7], [8]], 'i+');
  const result = [
    rows.map((row) => [row.height, row.getCell('B').font?.bold, row.getCell('E').font?.italic]),
    book.definedNames.getRanges('Items'),
  ];
  sheet.duplicateRow(4, 1, true);
  sheet.spliceColumns(2, 0, ['X', 'Y']);
  result.push(
    sheet.getColumn('tag').number,
    sheet.getColumn('tag').width,
    sheet.getCell('C5').numFmt,
  );
  sheet.getRow(4).splice(1, 1, 7, 8);
  sheet.spliceRows(2, 1);
  for (let r = 1; r <= sheet.rowCount; r++) result.push(sheet.getRow(r).values.slice(1));
  return result;
}
assert.deepEqual(gridEdits(Workbook), gridEdits(ExcelJS.Workbook));
console.log('ExcelJS grid editing, row styles and named range shifts match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Formats');
  const stops = [
    { position: 0, color: { argb: 'FF112233' } },
    { position: 1, color: { theme: 3, tint: 0.25 } },
  ];
  const c = sheet.getCell('A1');
  c.value = 'Title';
  c.font = {
    name: 'Aptos',
    size: 14,
    bold: true,
    underline: 'double',
    vertAlign: 'superscript',
    family: 2,
    scheme: 'major',
    charset: 1,
    strike: true,
    outline: true,
    color: { theme: 4, tint: -0.25 },
  };
  c.alignment = {
    horizontal: 'distributed',
    vertical: 'justify',
    readingOrder: 'rtl',
    textRotation: -45,
    shrinkToFit: true,
    indent: 2,
  };
  c.border = {
    left: { style: 'mediumDashDot', color: { argb: 'FF223344' } },
    diagonal: { style: 'thin', up: true, down: true, color: { theme: 1 } },
  };
  c.fill = { type: 'gradient', gradient: 'path', center: { left: 0.15, top: 0.35 }, stops };
  sheet.getCell('D4').fill = {
    type: 'gradient',
    gradient: 'path',
    center: { left: 0.2, top: 0.35, right: 0, bottom: 0.6 },
    stops,
  };
  sheet.getCell('E5').fill = {
    type: 'gradient',
    gradient: 'path',
    center: { left: 0, top: 0 },
    stops,
  };
  c.protection = { locked: false, hidden: true };
  sheet.getCell('B2').fill = { type: 'gradient', gradient: 'angle', degree: 90, stops };
  sheet.getCell('C3').fill = {
    type: 'pattern',
    pattern: 'darkTrellis',
    fgColor: { theme: 2 },
    bgColor: { argb: 'FF556677' },
  };
  const reopened = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  const copy = reopened.getCell('A1');
  for (const key of Object.keys(c.font)) assert.deepEqual(copy.font[key], c.font[key], key);
  for (const key of ['alignment', 'border', 'fill', 'protection'])
    assert.deepEqual(copy[key], c[key], key);
  for (const address of ['B2', 'C3', 'D4', 'E5'])
    assert.deepEqual(reopened.getCell(address).fill, sheet.getCell(address).fill);
}
console.log('ExcelJS font, fill, alignment, border and protection records match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Rules');
  sheet.addConditionalFormatting({
    ref: 'B2:B8',
    rules: [
      {
        type: 'expression',
        formulae: ['B2<0'],
        priority: 1,
        style: {
          font: { bold: true },
          fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFEEEEDD' } },
        },
      },
      { type: 'cellIs', operator: 'between', formulae: [0, 10], priority: 2 },
      { type: 'aboveAverage', aboveAverage: false, priority: 3 },
      { type: 'top10', rank: 2, percent: true, bottom: true, priority: 4 },
    ],
  });
  sheet.addConditionalFormatting({
    ref: 'C2:C8',
    rules: [
      { type: 'timePeriod', timePeriod: 'yesterday', priority: 5 },
      { type: 'containsText', operator: 'containsErrors', priority: 6 },
      { type: 'containsText', operator: 'containsText', text: 'Hello', priority: 7 },
    ],
  });
  const copy = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  const [a, b] = copy.conditionalFormattings;
  assert.equal(a.ref, 'B2:B8');
  assert.equal(a.rules[0].style.font.bold, true);
  assert.equal(a.rules[0].style.fill.bgColor.argb, 'FFEEEEDD');
  assert.deepEqual(a.rules[1].formulae, ['0', '10']);
  assert.equal(a.rules[2].aboveAverage, false);
  assert.equal(a.rules[3].rank, 2);
  assert.equal(b.rules[0].timePeriod, 'yesterday');
  assert.equal(b.rules[1].operator, 'containsErrors');
  assert.deepEqual(b.rules[2].formulae, ['NOT(ISERROR(SEARCH("Hello",C2)))']);
}
console.log('ExcelJS standard conditional formatting and differential styles match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Scale');
  const limits = [{ type: 'min' }, { type: 'max' }];
  const mapping = [{ iconSet: '3Arrows' }, { iconSet: 'NoIcons' }, { iconSet: '5Boxes' }];
  const palette = {
    borderColor: { argb: 'FF001122' },
    negativeFillColor: { argb: 'FFFF1133' },
    negativeBorderColor: { theme: 4, tint: 0.25 },
    axisColor: { argb: 'FF330011' },
  };
  const cfvo = [
    { type: 'percent', value: 0 },
    { type: 'percent', value: 33 },
    { type: 'percent', value: 67 },
  ];
  sheet.addConditionalFormatting({
    ref: 'A1:A6',
    rules: [
      { type: 'colorScale', cfvo: limits, color: [{ argb: 'FFAA0000' }, { argb: 'FF00AA00' }] },
      { type: 'iconSet', iconSet: '3Arrows', showValue: false, reverse: true, cfvo },
      {
        type: 'dataBar',
        minLength: 10,
        maxLength: 90,
        gradient: false,
        border: true,
        negativeBarColorSameAsPositive: false,
        negativeBarBorderColorSameAsPositive: false,
        ...structuredClone(palette),
        cfvo: limits,
        color: { argb: 'FF123456' },
      },
      { type: 'iconSet', iconSet: '3Stars', cfvo },
      { type: 'iconSet', iconSet: '3Flags', custom: true, cfvo, icons: structuredClone(mapping) },
    ],
  });
  const copy = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  const rules = copy.conditionalFormattings.flatMap((g) => g.rules);
  assert.equal(rules.length, 5);
  assert.deepEqual(
    rules.find((r) => r.iconSet === '3Flags').icons,
    mapping.map(({ iconSet }, iconId) => ({ iconSet, iconId })),
  );
  assert.equal(rules.find((r) => r.type === 'colorScale').color[1].argb, 'FF00AA00');
  assert.equal(rules.find((r) => r.iconSet === '3Arrows').showValue, false);
  assert.deepEqual(rules.find((r) => r.iconSet === '3Stars').cfvo, cfvo);
  const bar = rules.find((r) => r.type === 'dataBar');
  assert.equal(bar.minLength, 10);
  assert.equal(bar.maxLength, 90);
  assert.equal(bar.border, true);
  assert.equal(bar.gradient, false);
  assert.equal(bar.color.argb, 'FF123456');
  assert.equal(bar.negativeBarColorSameAsPositive, false);
  assert.equal(bar.negativeBarBorderColorSameAsPositive, false);
  for (const [key, value] of Object.entries(palette)) assert.deepEqual(bar[key], value, key);
}
console.log('ExcelJS scales, data bars and standard and extended icon sets match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Protected');
  const settings = {
    spinCount: 10,
    objects: false,
    selectLockedCells: false,
    insertRows: true,
    sort: true,
    autoFilter: true,
  };
  await sheet.protect('Synthetic 李', settings);
  const copy = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.sheetProtection.sheet, true);
  for (const key of [...Object.keys(settings), 'saltValue', 'hashValue', 'algorithmName'])
    assert.equal(copy.sheetProtection[key], sheet.sheetProtection[key], key);
  copy.unprotect();
  assert.ok(!copy.sheetProtection);
}
console.log('ExcelJS worksheet permissions and SHA-512 protection records match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Orders');
  const table = sheet.addTable({
    name: 'OrdersList',
    ref: 'B2',
    totalsRow: true,
    style: { theme: 'TableStyleDark2', showRowStripes: true },
    columns: [{ name: 'Item' }, { name: 'Units', totalsRowFunction: 'sum', filterButton: true }],
    rows: [
      ['Pen', 2],
      ['Book', 3],
    ],
  });
  assert.equal(sheet.getCell('C5').formula, 'SUBTOTAL(109,OrdersList[Units])');
  table.addRow(['Ink', 9], 1);
  table.removeRows(0, 1);
  table.ref = 'D3';
  table.commit();
  const loaded = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  for (const tab of [sheet, loaded]) {
    const result = tab.getTable('OrdersList');
    assert.equal(result.name, 'OrdersList');
    assert.equal(result.getColumn(1).name, 'Units');
    assert.equal(result.getColumn(1).filterButton, true);
    assert.equal(result.showRowStripes, true);
    assert.equal(tab.getCell('D4').value, 'Ink');
    assert.equal(tab.getCell('E5').value, 3);
    assert.equal(tab.getCell('E6').formula, 'SUBTOTAL(109,OrdersList[Units])');
    assert.equal(tab.getCell('B2').value, null);
  }
  const themes = [null];
  for (const [shade, max] of [
    ['Light', 21],
    ['Medium', 28],
    ['Dark', 11],
  ])
    for (let n = 1; n <= max; n++) themes.push('TableStyle' + shade + n);
  const catalog = new Source(),
    styles = catalog.addWorksheet('Themes');
  for (const [i, theme] of themes.entries())
    styles.addTable({
      name: 'Sample_' + i,
      ref: 'A' + (i * 3 + 1),
      columns: [{ name: 'Item' }],
      rows: [['x']],
      style: { theme },
    });
  const imported = (await new Reader().xlsx.load(await catalog.xlsx.writeBuffer())).getWorksheet();
  for (const [i, theme] of themes.entries()) {
    const item = imported.getTable('Sample_' + i);
    // ExcelJS's theme getter reads style.name while its reader stores style.theme.
    assert.equal(Reader === Workbook ? item.theme : item.table.style.theme, theme);
  }
}
console.log('ExcelJS table headers, filters, relocation, row editing and totals match');

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source(),
    sheet = book.addWorksheet('Notes');
  sheet.getCell('A1').value = 'Plain';
  sheet.getCell('A1').note = 'Notice & text';
  sheet.getCell('B3').value = 'Rich';
  sheet.getCell('B3').note = {
    texts: [
      { text: 'Bold', font: { bold: true, color: { argb: 'FF112233' } } },
      { text: ' normal' },
    ],
    margins: { insetmode: 'custom', inset: [0.1, 0.2, 0.3, 0.4] },
    protection: { locked: 'False', lockText: 'True' },
    editAs: 'oneCells',
  };
  const loaded = (await new Reader().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(loaded.getCell('A1').note, 'Notice & text');
  const note = loaded.getCell('B3').note;
  assert.equal(note.texts[0].font.bold, true);
  assert.equal(note.texts[1].text, ' normal');
  assert.equal(note.editAs, 'oneCells');
  assert.deepEqual(note.margins, sheet.getCell('B3').note.margins);
  assert.deepEqual(note.protection, sheet.getCell('B3').note.protection);
}
console.log('ExcelJS plain notes, rich runs, margins and positioning match');

for (const [Source, Reader] of [
  [ExcelJS.Workbook, Workbook],
  [Workbook, ExcelJS.Workbook],
]) {
  const data = Buffer.from(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
    'base64',
  );
  const book = new Source(),
    sheet = book.addWorksheet();
  const id = book.addImage({ extension: 'png', buffer: data });
  assert.equal(id, 0);
  sheet.addImage(id, 'B2:D4');
  const position = { col: 1.5, row: 2.25 };
  assert.equal(ExcelJS.Anchor, undefined);
  sheet.addImage(id, {
    tl: Source === Workbook ? new ExcelTS.Anchor(position) : position,
    ext: { width: 120, height: 80 },
    hyperlinks: { hyperlink: 'https://example.org', tooltip: 'Open' },
  });
  sheet.addBackgroundImage(id);
  const copy = await new Reader().xlsx.load(await book.xlsx.writeBuffer());
  const loaded = copy.getWorksheet();
  assert.equal(loaded.getBackgroundImageId(), 0);
  assert.deepEqual(Buffer.from(copy.getImage(0).buffer), data);
  const [rect, fixed] = loaded.getImages();
  assert.equal(rect.range.br.col, 4);
  assert.equal(rect.range.br.row, 4);
  assert.deepEqual(fixed.range.tl.model, {
    nativeCol: 1,
    nativeRow: 2,
    nativeColOff: 320000,
    nativeRowOff: 45000,
  });
  assert.deepEqual(fixed.range.ext, { width: 120, height: 80 });
  assert.deepEqual(fixed.range.hyperlinks, { hyperlink: 'https://example.org', tooltip: 'Open' });
}
console.log('ExcelJS images, worksheet backgrounds, fractional anchors and links match');

{
  const backgrounds = [
    {
      extension: 'png',
      buffer: Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
        'base64',
      ),
    },
    {
      extension: 'gif',
      buffer: Buffer.from('R0lGODlhAQABAIAAAAAAAP///ywAAAAAAQABAAACAUwAOw==', 'base64'),
    },
  ];
  function verifyBackground(book) {
    const id = book.getWorksheet(1).getBackgroundImageId();
    assert.equal(typeof id, 'number');
    assert.deepEqual(Buffer.from(book.getImage(id).buffer), backgrounds[1].buffer);
  }
  for (const [Source, Reader] of [
    [ExcelJS.Workbook, Workbook],
    [Workbook, ExcelJS.Workbook],
  ]) {
    const book = new Source();
    const sheet = book.addWorksheet('Backgrounds');
    const ids = backgrounds.map((image) => book.addImage({ ...image }));
    assert.equal(sheet.getBackgroundImageId(), undefined);
    assert.equal(sheet.model.media.length, 0);
    sheet.addBackgroundImage(ids[0]);
    assert.equal(sheet.getBackgroundImageId(), ids[0]);
    assert.deepEqual(
      sheet.model.media.map((item) => item.imageId),
      [ids[0]],
    );
    sheet.addBackgroundImage(ids[1]);
    // Both document implementations expose the first assignment through the getter.
    assert.equal(sheet.getBackgroundImageId(), ids[0]);
    assert.deepEqual(
      sheet.model.media.map((item) => item.imageId),
      ids,
    );
    const loaded = await new Reader().xlsx.load(await book.xlsx.writeBuffer());
    verifyBackground(loaded);
  }
  for (const [lib, Reader] of [
    [ExcelJS, Workbook],
    [ExcelTS, ExcelJS.Workbook],
  ]) {
    const writer = new lib.stream.xlsx.WorkbookWriter();
    const ids = backgrounds.map((image) => writer.addImage({ ...image }));
    // ExcelJS calls addMedia internally. Explicit staging there would add a duplicate member.
    if (lib === ExcelTS) await writer.addMedia();
    const sheet = writer.addWorksheet('Logo');
    assert.equal(sheet.getBackgroundImageId(), undefined);
    sheet.addBackgroundImage(ids[0]);
    assert.equal(sheet.getBackgroundImageId(), ids[0]);
    sheet.addBackgroundImage(ids[1]);
    assert.equal(sheet.getBackgroundImageId(), ids[1]);
    sheet.addRow(['Sample']).commit();
    await writer.commit();
    const loaded = await new Reader().xlsx.load(writer.stream.read());
    verifyBackground(loaded);
  }
  console.log('ExcelJS repeated document and streaming backgrounds preserve the final image bytes');
}

{
  const b = new Workbook();
  const s = b.addWorksheet('Options');
  s.addRow([
    ' spaced 李 ',
    { richText: [{ text: 'Blue', font: { bold: true } }, { text: ' text' }] },
    { text: 'Link', hyperlink: 'https://example.org/' },
    new Date('2024-03-01T00:00:00Z'),
  ]);
  s.getCell('A1').font = { bold: true };
  for (const compression of ['STORE', 'DEFLATE']) {
    const bytes = await b.xlsx.writeBuffer({
      useSharedStrings: false,
      useStyles: false,
      zip: { compression },
    });
    assert.equal(bytes[8], compression === 'STORE' ? 0 : 8);
    const other = await new ExcelJS.Workbook().xlsx.load(bytes);
    const row = other.getWorksheet(1).getRow(1);
    assert.equal(row.getCell(1).value, ' spaced 李 ');
    assert.equal(row.getCell(1).font?.bold, undefined);
    assert.equal(row.getCell(2).text, 'Blue text');
    assert.equal(row.getCell(2).value.richText[0].font.bold, true);
    assert.equal(row.getCell(3).hyperlink, 'https://example.org/');
    assert.deepEqual(row.getCell(4).value, s.getCell('D1').value);
  }
  console.log('ExcelJS reads inline text, rich runs, dates and links with both compression modes');
}

{
  const b = new ExcelJS.Workbook();
  const s = b.addWorksheet('Selective');
  s.getCell('A1').value = { text: 'Go', hyperlink: 'https://example.org/' };
  s.getCell('A2').value = 'Visible';
  s.getCell('B1').dataValidation = { type: 'list', formulae: ['"A,B"'] };
  s.mergeCells('C1:D1');
  s.getColumn(1).width = 30;
  const bytes = await b.xlsx.writeBuffer();
  for (const ignoreNodes of [
    ['mergeCells', 'cols', 'hyperlinks', 'dataValidations'],
    ['sheetData', 'mergeCells'],
    ['row'],
  ]) {
    const summary = async (Book) => {
      const sheet = (await new Book().xlsx.load(bytes, { ignoreNodes })).getWorksheet(1);
      return [
        sheet.rowCount,
        sheet.getColumn(1).width,
        sheet.getCell('A1').value,
        sheet.getCell('A2').value,
        sheet.getCell('B1').dataValidation?.type,
        sheet.getCell('D1').isMerged,
      ];
    };
    assert.deepEqual(await summary(Workbook), await summary(ExcelJS.Workbook));
  }
  console.log(
    'ExcelJS worksheet section selection matches for data, merges, columns, links and validations',
  );
}

{
  for (const transform of [
    ([id, name]) => ({ id, name }),
    ([id, name]) => [
      ['id', id],
      ['name', name],
    ],
    ([id, name], done) => done(null, id === 1 ? undefined : { id, name }),
  ])
    for (const headers of [false, true, ['name', 'id']]) {
      const write = async (Book) => {
        const b = new Book();
        b.addWorksheet().addRows([
          [1, 'Ada'],
          [2, 'Ben'],
        ]);
        return new TextDecoder().decode(
          await b.csv.writeBuffer({
            formatterOptions: { transform, headers, quoteColumns: { name: true } },
          }),
        );
      };
      assert.equal(await write(Workbook), await write(ExcelJS.Workbook));
    }
  console.log('ExcelJS CSV object, pair-list and callback transforms match with quote maps');
}

{
  const dimensions = (Book) => {
    const s = new Book().addWorksheet();
    const r = s.dimensions,
      result = [];
    const save = () =>
      result.push([
        r.tl,
        r.br,
        r.range,
        r.$range,
        r.shortRange,
        r.$shortRange,
        r.count,
        r.contains('C3'),
        r.contains('Other!C3'),
      ]);
    save();
    r.expandToAddress('F7');
    save();
    s.getCell('B3').value = 'Name';
    s.getCell('D3').value = 3;
    r.expandRow(s.getRow(3));
    save();
    r.decode([4, 4, 2, 2, 'July Data']);
    save();
    r.expand(1, 1, 5, 6);
    save();
    return result;
  };
  assert.deepEqual(dimensions(Workbook), dimensions(ExcelJS.Workbook));
  console.log('ExcelJS range expansion, sheet names and containment match');
}

{
  const inspect = (Book) => {
    const b = new Book();
    const s = b.addWorksheet('Data');
    const names = b.definedNames;
    const m = names.getMatrix('Area');
    const missing = m.findCell('Data!B2');
    m.addCell('Data!C3');
    m.getCell('Data!B2');
    m.getCellAt('Data', 3, 2);
    m.addCell('Data!C2');
    return [
      missing,
      s.rowCount,
      { ...m.findCell('Data!B2') },
      m.map((c) => c.address),
      names.getRanges('Alias', m),
    ];
  };
  assert.deepEqual(inspect(Workbook), inspect(ExcelJS.Workbook));
  console.log('ExcelJS named matrix point access, iteration and ranges match');
}

{
  function sampleRow(Book) {
    const s = new Book().addWorksheet('Models');
    const r = s.addRow([
      null,
      2,
      'Text',
      false,
      new Date('2024-03-01'),
      { text: 'Visit', hyperlink: 'https://example.org/', tooltip: 'Link' },
      { formula: '1-1', result: 0 },
      { error: '#DIV/0!' },
      { richText: [{ text: 'Rich', font: { bold: true } }] },
    ]);
    r.height = 23;
    r.getCell(1).note = 'plain';
    r.getCell(2).font = { bold: true };
    return r;
  }
  // Ignore optional properties set to undefined on the ExcelJS model.
  const snapshot = (row) => JSON.parse(JSON.stringify(row.model));
  const expected = sampleRow(ExcelJS.Workbook);
  const actual = sampleRow(Workbook);
  assert.deepEqual(snapshot(actual), snapshot(expected));
  const row = new Workbook().addWorksheet('Models').getRow(1);
  row.model = expected.model;
  assert.deepEqual(snapshot(row), snapshot(expected));
  const upstream = new ExcelJS.Workbook().addWorksheet('Models').getRow(1);
  upstream.model = actual.model;
  assert.deepEqual(snapshot(upstream), snapshot(expected));
  console.log('ExcelJS typed cell models and sparse row replacement match in both directions');
}

{
  function source(Book) {
    const b = new Book(),
      s = b.addWorksheet('Orders');
    b.title = 'Report';
    s.columns = [
      { header: 'Item', key: 'item', width: 19 },
      { header: 'Units', key: 'units', width: 14 },
    ];
    s.addRow(['Pen', 4]);
    s.getCell('B2').name = 'Quantity';
    s.getCell('B2').note = 'Units';
    s.getCell('C2').value = { formula: 'B2*2', result: 8 };
    s.getCell('A4').value = 'Span';
    s.mergeCells('A4:C4');
    s.getCell('B2').dataValidation = { type: 'whole', operator: 'greaterThan', formulae: [0] };
    s.views = [{ state: 'frozen', ySplit: 1 }];
    return b;
  }
  const summary = (b) => {
    const s = b.getWorksheet(1);
    return [
      b.title,
      s.name,
      s.getColumn(1).width,
      s.getCell('A1').value,
      s.getCell('B2').value,
      s.getCell('B2').note,
      s.getCell('B2').name,
      s.getCell('C2').result,
      s.getCell('C4').master.address,
      s.getCell('B2').dataValidation.type,
      s.views[0].ySplit,
    ];
  };
  for (const [From, To] of [
    [Workbook, ExcelJS.Workbook],
    [ExcelJS.Workbook, Workbook],
  ]) {
    const original = source(From);
    const copy = new To();
    copy.model = original.model;
    assert.deepEqual(summary(copy), summary(original));
    const reloaded = await new From().xlsx.load(await copy.xlsx.writeBuffer());
    assert.deepEqual(summary(reloaded), summary(original));
  }
  console.log('ExcelJS workbook and worksheet models transfer, including merges and names');
}
{
  const b = new ExcelJS.Workbook();
  b.addWorksheet('Colors').getCell('A1').font = { color: { theme: 4 } };
  const imported = await new Workbook().xlsx.load(await b.xlsx.writeBuffer());
  const model = imported.model;
  assert.match(model.themes.theme1, /4F81BD/);
  model.themes.theme1 = model.themes.theme1.replace('4F81BD', '016E79');
  imported.model = model;
  imported.getWorksheet().getCell('A1').value = 'Theme';
  const other = await new ExcelJS.Workbook().xlsx.load(await imported.xlsx.writeBuffer());
  assert.match(other.model.themes.theme1, /016E79/);
  assert.equal(other.getWorksheet(1).getCell('A1').font.color.theme, 4);
  other.clearThemes();
  imported.clearThemes();
  assert.equal(imported.model.themes, other.model.themes);
  console.log('ExcelJS theme color edits and clearing match');
}
{
  function direct(Book, ignoreStyle) {
    const b = new Book(),
      s = b.addWorksheet('Direct'),
      r = s.getRow(1),
      a = r.getCell(1),
      f = r.getCell(2);
    a.font = { bold: true };
    f.font = { italic: true };
    a.value = 12;
    const log = [];
    const save = () =>
      log.push([
        a.isMerged,
        f.isMerged,
        f.master.address,
        f.value,
        f.font?.bold,
        f.font?.italic,
        s.hasMerges,
      ]);
    a.addMergeRef();
    save();
    a.releaseMergeRef();
    save();
    f.merge(a, ignoreStyle);
    save();
    f.value = 22;
    save();
    f.unmerge();
    save();
    r.commit();
    return log;
  }
  for (const ignoreStyle of [false, true])
    assert.deepEqual(direct(Workbook, ignoreStyle), direct(ExcelJS.Workbook, ignoreStyle));
  console.log('ExcelJS direct cell links, independent styles, merge counts and unmerge match');
}

{
  const inspect = (b) => {
    const s = b.getWorksheet('Rows');
    return [
      s.getCell('A1').value,
      s.getCell('B2').value,
      s.getCell('A2').value,
      s.getCell('B2').numFmt,
      s.getCell('A2').font.bold,
      s.getCell('C2').result,
      s.getCell('D2').hyperlink,
      b.getWorksheet('Other').getCell('B3').value,
    ];
  };
  for (const [From, To] of [
    [ExcelJS, ExcelTS],
    [ExcelTS, ExcelJS],
  ]) {
    const w = new From.stream.xlsx.WorkbookWriter({ useStyles: true, useSharedStrings: true });
    const s = w.addWorksheet('Rows'),
      other = w.addWorksheet('Other');
    s.addRow(['Name', 'Units']).commit();
    other.getRow(3).getCell(2).value = 'Second';
    const row = s.addRow([
      '梅',
      4,
      { formula: 'B2*2', result: 8 },
      { text: 'Site', hyperlink: 'https://example.org/' },
    ]);
    row.getCell(1).font = { bold: true };
    row.getCell(2).numFmt = '0.00';
    row.commit();
    assert.throws(() => s.getRow(1));
    s.commit();
    other.commit();
    await w.commit();
    const reloaded = await new To.Workbook().xlsx.load(w.stream.read());
    assert.deepEqual(inspect(reloaded), [
      'Name',
      4,
      '梅',
      '0.00',
      true,
      8,
      'https://example.org/',
      'Second',
    ]);
  }
  console.log(
    'ExcelJS streaming output, commit order and formatted cells match in both directions',
  );
}

{
  assert.equal(ExcelJS.config, undefined);
  for (const key of Object.keys(ExcelJS)) assert.ok(key in ExcelTS, 'Missing Node export ' + key);
  for (const name of [
    'ValueType',
    'FormulaType',
    'RelationshipType',
    'DocumentType',
    'ReadingOrder',
    'ErrorValue',
  ])
    for (const [key, value] of Object.entries(ExcelJS[name]))
      assert.equal(ExcelTS[name][key], value);
  async function runtime(lib) {
    const book = new lib.Workbook();
    const sheet = book.addWorksheet('Data');
    sheet.getColumn(1).key = 'item';
    sheet.addRow({ item: '<sample>\'&"' });
    const html = sheet.getCell('A1').html;
    const range = sheet.dimensions;
    range.setTLBR(3, 3, 2, 2, 'Sample');
    const visited = [];
    range.forEachAddress((...args) => visited.push(args));
    const model = book.model;
    const container = new lib.ModelContainer(model);
    assert.equal(container.model, model);
    const bytes = await container.xlsx.writeBuffer();
    const empty = new lib.ModelContainer();
    assert.equal(await empty.xlsx.load(bytes), empty);
    assert.throws(() => book.xlsx.createInputStream(), /deprecated/);
    sheet.getRow(1).values = null;
    return {
      visited,
      html,
      range: range.range,
      blank: sheet.getRow(1).values,
      bytes: Buffer.isBuffer(bytes),
      value: empty.model.worksheets[0].rows[0].cells[0].value,
    };
  }
  assert.deepEqual(await runtime(ExcelTS), await runtime(ExcelJS));
  console.log('ExcelJS Node exports, enum values, model container, HTML and range callbacks match');
}

{
  function runtimeEdits(lib) {
    const book = new lib.Workbook(),
      sheet = book.addWorksheet('Data'),
      copy = book.addWorksheet('Copy');
    const names = book.definedNames,
      matrix = names.getMatrix('Sample');
    matrix.addCell('Data!A1:B2');
    matrix.addCell('Data!C3');
    matrix.spliceRows('Data', 2, 0, 1);
    names.normaliseMatrix(matrix, 'Data');
    names.spliceColumns('Data', 2, 0, 1);
    const addresses = [];
    matrix.forEachInSheet('Data', (cell, row, col) => addresses.push([cell.address, row, col]));
    const table = sheet.addTable({
      name: 'Sales',
      ref: 'D5',
      totalsRow: true,
      columns: [{ name: 'Item' }, { name: 'Units', totalsRowFunction: 'sum' }],
      rows: [['Pen', 5]],
    });
    const column = table.getColumn(1);
    table.cacheState();
    table.model.rows[0][1] = 8;
    table.validate();
    table.load(copy);
    table.store();
    column.name = 'Pieces';
    table.commit();
    const { autoFilterRef, tableRef, tl } = table.model;
    return {
      addresses,
      autoFilterRef,
      tableRef,
      tl,
      header: sheet.getCell('E5').value,
      value: copy.getCell('E6').value,
      formula: table.getFormula(column),
    };
  }
  assert.deepEqual(runtimeEdits(ExcelTS), runtimeEdits(ExcelJS));
  console.log('ExcelJS named matrix splices, table model, validation, copy and store match');
}

for (const [Source, Reader] of [
  [Workbook, ExcelJS.Workbook],
  [ExcelJS.Workbook, Workbook],
]) {
  const book = new Source();
  const link = { text: 'Sheet2', hyperlink: "#'Sheet2'!A1", tooltip: 'Details' };
  book.addWorksheet('First').getCell('A1').value = link;
  book.addWorksheet('Sheet2').addRow([5]);
  book.getWorksheet(2).getCell('A1').name = 'Item.Price';
  const named = { text: 'Price', hyperlink: '#Item.Price' };
  book.getWorksheet(1).getCell('B1').value = named;
  const loaded = await new Reader().xlsx.load(await book.xlsx.writeBuffer());
  // ExcelJS writes tooltip XML but drops it on its own read path.
  const expectedLink =
    Reader === ExcelJS.Workbook ? { text: link.text, hyperlink: link.hyperlink } : link;
  assert.deepEqual(loaded.getWorksheet(1).getCell('A1').value, expectedLink);
  assert.deepEqual(loaded.getWorksheet(1).getCell('B1').value, named);
  assert.equal(loaded.getWorksheet(2).getCell('A1').name, 'Item.Price');
}
console.log('ExcelJS internal A1 and defined name hyperlinks match in both directions');

for (const [source, receiver] of [
  [ExcelJS, ExcelTS],
  [ExcelTS, ExcelJS],
]) {
  const writer = new source.stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Rows');
  const input = sheet.stream;
  assert.equal(input, sheet.stream);
  assert.equal(input.isPaused(), true);
  const events = [];
  input.on('finish', () => events.push('finish'));
  input.once('zipped', () => events.push('zipped'));
  sheet.addRow(['ordinary']).commit();
  assert.equal(await input.write('<row r="2"><c r="A2"><v>21</v></c></row>'), true);
  sheet.commit();
  assert.deepEqual(events, ['zipped', 'finish']);
  await writer.commit();
  const book = await new receiver.Workbook().xlsx.load(writer.stream.read());
  assert.equal(book.getWorksheet(1).getCell('A2').value, 21);
}
console.log('ExcelJS worksheet XML writes and completion events match in both directions');
