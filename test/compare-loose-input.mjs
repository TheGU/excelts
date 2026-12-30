// Run every accepted loose input in ExcelJS 4.4.0 and ExcelTS, then read both
// files with ExcelJS. A case with `differs` records an intentional difference:
// ExcelTS writes what the case says instead of what ExcelJS writes.
// Usage: node test/compare-loose-input.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { createRequire } from 'node:module';
import { PassThrough } from 'node:stream';
import { resolve } from 'node:path';
import * as ExcelTS from '@thegu/excelts';

if (!process.argv[2]) throw new Error('Pass the isolated ExcelJS prefix');
const ref = createRequire(resolve(process.argv[2], 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const Zip = ref('jszip');

async function run(library, { build, read }) {
  const book = new library.Workbook();
  const sheet = book.addWorksheet('S');
  await build(sheet, book);
  const bytes = await book.xlsx.writeBuffer();
  const copy = new ExcelJS.Workbook();
  await copy.xlsx.load(bytes);
  return read(copy.getWorksheet('S'), copy, await Zip.loadAsync(bytes));
}

const cases = [];
const add = (name, build, read, differs) => cases.push({ name, build, read, differs });
const A1 = (sheet) => sheet.getCell('A1').value;
const value = (name, input, differs) =>
  add(name, (sheet) => (sheet.getCell('A1').value = input), A1, differs);

// Formulas. ExcelJS keeps the equals sign, which Excel has to repair.
value('leading equals', { formula: '=A2+1' }, { formula: 'A2+1' });
value('spaced equals', { formula: ' = A2+1', result: 2 }, { formula: 'A2+1', result: 2 });
// ExcelJS stores these records as JSON text. ExcelTS keeps the result.
value('empty formula', { formula: '' }, null);
value('null formula', { formula: null, result: 'kept' }, 'kept');
value('absent formula', { formula: undefined, result: 3 }, 3);
value('NaN result', { formula: 'A2', result: NaN });
add(
  'table formulas',
  (sheet) =>
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [
        { name: 'a' },
        { name: 'b', totalsRowFunction: 'custom', totalsRowFormula: '=1+1' },
      ],
      rows: [[1, { formula: '=A2' }]],
    }),
  (sheet) => [sheet.getCell('B2').value, sheet.getCell('B3').value],
  [{ formula: 'A2' }, { formula: '1+1' }],
);

// Dates outside the years Excel displays.
for (const [name, time] of [
  ['1850', Date.UTC(1850, 0, 1, 12)],
  ['1899-12-29', Date.UTC(1899, 11, 29)],
  ['year 12000', Date.UTC(12000, 1, 1)],
])
  for (const date1904 of [false, true])
    add(
      `${name} 1904=${date1904}`,
      (sheet, book) => {
        book.properties.date1904 = date1904;
        sheet.getCell('A1').value = new Date(time);
      },
      A1,
    );

value('unpaired surrogate', 'a\ud800b');
value('rich surrogate', { richText: [{ text: 'a\udc00' }, { text: 'b' }] });
add(
  'note and header surrogate',
  (sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').note = 'n\ud800';
    sheet.headerFooter.oddHeader = 'h\udc00';
  },
  (sheet) => [sheet.getCell('A1').note, sheet.headerFooter.oddHeader],
);

const url = 'https://example.com/';
// ExcelJS stores a link without a label or a target as JSON text.
value('link without text', { hyperlink: url }, { text: url, hyperlink: url });
value('link null text', { text: null, hyperlink: url }, { text: url, hyperlink: url });
value('empty target', { text: 'a', hyperlink: '' }, 'a');
value('null target', { text: 'a', hyperlink: null }, 'a');
value('absent target', { text: 'a', hyperlink: undefined }, 'a');
value('null tooltip', { text: 'a', hyperlink: url, tooltip: null });
value('numeric run', { richText: [{ text: 5 }] });

// Styles. The writers differ in the records they add around the default font,
// which carry no visible format.
function visible({ font, fill, border, alignment, ...style }) {
  // A false flag is the default. ExcelJS leaves it out.
  const placed = Object.entries(alignment ?? {}).filter(([, value]) => value !== false);
  // An edge with style 'none' has no line.
  const lines = Object.entries(border ?? {}).filter(([, edge]) => edge.style !== 'none');
  const plain = font && font.name === 'Calibri' && font.size === 11 && !font.bold;
  return {
    ...style,
    ...(placed.length && { alignment: Object.fromEntries(placed) }),
    ...(font && !plain && { font }),
    ...(fill && fill.pattern !== 'none' && { fill }),
    ...(lines.length && { border: Object.fromEntries(lines) }),
  };
}
const styled = (name, apply, differs) =>
  add(
    name,
    (sheet) => {
      sheet.getCell('A1').value = 1;
      apply(sheet.getCell('A1'), sheet);
    },
    (sheet) => visible(sheet.getCell('A1').style),
    differs,
  );
const style = (name, key, input, differs) =>
  styled(`style ${name}`, (cell) => (cell[key] = input), differs);
style('vertical center', 'alignment', { vertical: 'center' });
style('unknown tokens', 'alignment', { horizontal: 'Middle', readingOrder: 'up', wrapText: 1 });
style('indent string', 'alignment', { indent: '1' });
style('rotation 255', 'alignment', { textRotation: 255 });
style('rotation string', 'alignment', { textRotation: '45', shrinkToFit: 0 });
style('border none', 'border', { top: { style: 'none' }, left: { style: 'thin', color: null } });
style('text color', 'font', { size: 12, color: 'FF0000' });
style('text fill color', 'fill', { type: 'pattern', pattern: 'solid', fgColor: 'FFFF00' });
style('font strings', 'font', { size: '12', bold: 1, italic: 0, color: null });
style('underline token', 'font', { underline: 'wavy', bold: true });
style('fill without type', 'fill', { pattern: 'solid', fgColor: { argb: 'FFFF0000' } });
style('unknown fill type', 'fill', { type: 'picture' });
style('numFmt null', 'numFmt', null);
style('numFmt number', 'numFmt', 2);
style('protection flags', 'protection', { locked: 0, hidden: 1 });
// ExcelJS writes an unlocked cell for null. ExcelTS treats null as unset.
style(
  'locked null',
  'protection',
  { locked: null, hidden: true },
  { protection: { locked: true, hidden: true } },
);
style('null components', 'style', { font: null, fill: null, border: null, alignment: null });

// Rows and columns.
add(
  'axis settings',
  (sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('B2').value = 2;
    sheet.getRow(1).height = '20';
    sheet.getRow(1).hidden = 1;
    sheet.getRow(1).outlineLevel = null;
    sheet.getRow(2).height = 0;
    sheet.getColumn(1).width = '12';
    sheet.getColumn(1).hidden = null;
    sheet.getColumn(2).width = null;
    sheet.getColumn(2).outlineLevel = '1';
  },
  (sheet) => [
    ...[1, 2].map((n) => {
      const { height, hidden, outlineLevel } = sheet.getRow(n);
      return { height, hidden, outlineLevel };
    }),
    ...[1, 2].map((n) => {
      const { width, hidden, outlineLevel } = sheet.getColumn(n);
      return { width, hidden, outlineLevel };
    }),
  ],
);
add(
  'headers and keys',
  (sheet) => {
    sheet.columns = [
      { header: 2024, key: 5 },
      { header: new Date('2024-05-01T00:00:00Z'), key: '' },
      { header: { richText: [{ text: 'Bold', font: { bold: true } }] }, key: null },
      { header: null, key: 'same' },
      { header: [1, 'two'], key: 'same' },
    ];
    sheet.addRow({ 5: 'five', same: 'last' });
  },
  (sheet) => [1, 2, 3].map((n) => sheet.getRow(n).values),
);

// Protection and filter.
const protect = (name, args, differs) =>
  add(
    name,
    async (sheet) => {
      sheet.getCell('A1').value = 1;
      await sheet.protect(...args);
    },
    (sheet) => JSON.parse(JSON.stringify(sheet.sheetProtection)),
    differs,
  );
protect('protect without arguments', []);
protect('protect with options only', [undefined, { sort: 1, formatCells: 0 }]);
// ExcelJS only locks objects for exactly false. ExcelTS reads 0 as false.
protect('objects zero', [undefined, { objects: 0 }], { sheet: true, objects: false });
add(
  'autoFilter null',
  (sheet) => {
    sheet.getCell('A1').value = 'a';
    sheet.autoFilter = 'A1:A2';
    sheet.autoFilter = null;
  },
  (sheet) => sheet.autoFilter ?? null,
);

// Views, page setup, sheet properties and validation.
const settings = (name, apply, read, differs) =>
  add(
    name,
    (sheet) => {
      sheet.getCell('A1').value = 1;
      apply(sheet);
    },
    (sheet) => JSON.parse(JSON.stringify(read(sheet) ?? null)),
    differs,
  );
const view = (name, input, differs) =>
  settings(
    `view ${name}`,
    (sheet) => (sheet.views = [input]),
    ({ views: [v] }) => ({
      state: v.state,
      ySplit: v.ySplit,
      topLeftCell: v.topLeftCell,
      zoomScale: v.zoomScale,
      showGridLines: v.showGridLines,
      tabSelected: v.tabSelected ?? false,
      // view="normal" is the default.
      style: v.style === 'normal' ? undefined : v.style,
    }),
    differs,
  );
// ExcelJS joins the string and 1 into the corner A11.
view(
  'numeric strings',
  { state: 'frozen', ySplit: '1', zoomScale: '90' },
  {
    state: 'frozen',
    ySplit: 1,
    topLeftCell: 'A2',
    zoomScale: 90,
    showGridLines: true,
    tabSelected: false,
  },
);
view('null settings', { state: null, style: null, showGridLines: null, activeCell: null });
view('empty and zero', { activeCell: '', zoomScale: 0 });
// ExcelJS only hides grid lines for exactly false. ExcelTS reads 0 as false.
view(
  'grid lines zero',
  { showGridLines: 0 },
  { state: 'normal', zoomScale: 100, showGridLines: false, tabSelected: false },
);
view('unknown state', { state: 'frozenSplit', ySplit: 1 });
view('style normal', { style: 'normal' });
view(
  'corner inside panes',
  { state: 'frozen', ySplit: 1, topLeftCell: 'A1' },
  // ExcelJS keeps the corner inside the frozen rows.
  {
    state: 'frozen',
    ySplit: 1,
    topLeftCell: 'A2',
    zoomScale: 100,
    showGridLines: true,
    tabSelected: false,
  },
);
const page = (name, input, differs) =>
  settings(
    `page ${name}`,
    (sheet) => Object.assign(sheet.pageSetup, input),
    ({ pageSetup }) =>
      Object.fromEntries(Object.keys(input).map((key) => [key, pageSetup[key] ?? null])),
    differs,
  );
page('numeric strings', { paperSize: '9', fitToWidth: '1' });
// ExcelJS cannot write a null page setting at all. ExcelTS treats it as unset.
// Zero names no paper. ExcelTS omits it.
page('paper size zero', { paperSize: 0 }, { paperSize: null });
page('flags', { fitToPage: 1, horizontalCentered: null });
// ExcelTS writes the schema default "none", which ExcelJS reads in that spelling.
page(
  'dropped tokens',
  { errors: 'bogus', pageOrder: 'bogus', cellComments: 'bogus' },
  { errors: 'displayed', pageOrder: 'downThenOver', cellComments: 'none' },
);
page('margins', { margins: { left: '0.1', right: 0, top: 0, bottom: 0, header: 0, footer: 0 } });
settings(
  'header and footer',
  (sheet) => (sheet.headerFooter = { differentFirst: 1, firstHeader: 'x', oddFooter: 5 }),
  ({ headerFooter }) => [headerFooter.differentFirst ?? false, headerFooter.firstHeader],
);
for (const [name, input] of [
  ['numeric string height', { defaultRowHeight: '20' }],
  ['zero height', { defaultRowHeight: 0 }],
  ['null width', { defaultColWidth: null }],
  ['null outline and tab', { outlineProperties: null, tabColor: null }],
])
  settings(
    `properties ${name}`,
    (sheet) => Object.assign(sheet.properties, input),
    ({ properties }) => [properties.defaultRowHeight, properties.defaultColWidth ?? null],
  );
for (const [name, rule] of [
  ['null flags', { allowBlank: null, showInputMessage: null }],
  ['flags', { allowBlank: 1, showErrorMessage: 1 }],
  ['number as text', { showErrorMessage: true, error: 5 }],
])
  settings(
    `validation ${name}`,
    (sheet) => (sheet.getCell('A1').dataValidation = { type: 'list', formulae: ['"a"'], ...rule }),
    (sheet) => {
      const read = sheet.getCell('A1').dataValidation;
      return { ...read, error: read.error === undefined ? null : String(read.error) };
    },
  );
settings(
  'conditional settings',
  (sheet) =>
    sheet.addConditionalFormatting({
      ref: 'A1:A3',
      rules: [{ type: 'expression', formulae: ['A1>1'], priority: '2', stopIfTrue: 0 }],
    }),
  (sheet) => sheet.conditionalFormattings[0].rules.map((rule) => rule.priority),
);

add(
  'note anchor token',
  (sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').note = { texts: [{ text: 'n' }], editAs: 'oneCell' };
  },
  (sheet) => sheet.getCell('A1').note.editAs,
);

// Tables.
for (const [name, extra] of [
  ['range ref', { ref: 'A1:B3' }],
  ['null rows', { headerRow: null, totalsRow: null }],
  ['row flags', { headerRow: 1, totalsRow: 0 }],
  ['unknown theme', { style: { theme: 'MyBrand' } }],
  ['empty theme', { style: { theme: '' } }],
  ['style flags', { style: { showRowStripes: 1, showColumnStripes: null } }],
  [
    'filter button null',
    {
      columns: [
        { name: 'a', filterButton: null },
        { name: ' ', filterButton: 0 },
      ],
    },
  ],
])
  add(
    `table ${name}`,
    (sheet) =>
      sheet.addTable({
        name: 'T',
        ref: 'A1',
        columns: [{ name: 'a' }, { name: 'b' }],
        rows: [
          [1, 2],
          [3, 4],
        ],
        ...extra,
      }),
    (sheet) => {
      const { table } = sheet.getTable('T');
      return [
        table.tableRef,
        table.headerRow ?? false,
        table.totalsRow ?? false,
        table.style?.theme || null,
        table.style?.showRowStripes ?? false,
        sheet.getRows(1, 3).map((row) => row.values),
      ];
    },
  );

// Validation alert styles, sheet and workbook options and document properties.
for (const [name, errorStyle] of [
  ['empty', ''],
  ['zero', 0],
  ['null', null],
])
  settings(
    `validation error style ${name}`,
    (sheet) =>
      (sheet.getCell('A1').dataValidation = { type: 'list', formulae: ['"a"'], errorStyle }),
    (sheet) => sheet.getCell('A1').dataValidation,
  );
add(
  'null sheet options',
  (sheet, book) => {
    book.addWorksheet('A', null);
    book.addWorksheet('B', { properties: null, pageSetup: null, headerFooter: null });
    book.addWorksheet('C', { state: null, views: null });
    sheet.state = undefined;
    sheet.views = null;
    book.views = null;
  },
  (sheet, book) => [book.views, book.worksheets.map(({ name, state }) => [name, state])],
);
add(
  'unset document properties',
  (sheet, book) =>
    Object.assign(book, {
      creator: null,
      lastModifiedBy: 0,
      company: null,
      created: null,
      modified: null,
      lastPrinted: null,
    }),
  (sheet, book) => [
    book.creator,
    book.lastModifiedBy,
    book.company,
    book.created instanceof Date,
    book.modified instanceof Date,
    book.lastPrinted ?? null,
  ],
);
for (const value of [2024, true])
  add(
    `document properties ${value}`,
    (sheet, book) => {
      for (const key of ['creator', 'title', 'subject', 'keywords', 'company', 'manager'])
        book[key] = value;
    },
    (sheet, book) =>
      [book.creator, book.title, book.subject, book.keywords, book.company, book.manager].map(
        String,
      ),
  );
for (const value of [null, 0, 1])
  add(
    `full calculation ${value}`,
    (sheet, book) => (book.calcProperties.fullCalcOnLoad = value),
    // ExcelJS leaves a false flag out and does not read it back.
    async (sheet, book, zip) =>
      /fullCalcOnLoad="1"/.test(await zip.file('xl/workbook.xml').async('string')),
  );

// Visual rule flags. ExcelJS writes a null flag as false. ExcelTS reads null as
// unset, so a flag that defaults to true stays on.
const barDefaults = {
  gradient: true,
  border: false,
  negativeBarColorSameAsPositive: true,
  negativeBarBorderColorSameAsPositive: true,
};
for (const value of [null, 0, 1]) {
  add(
    `data bar flags ${value}`,
    (sheet) =>
      sheet.addConditionalFormatting({
        ref: 'A1:A3',
        rules: [
          {
            type: 'dataBar',
            cfvo: [{ type: 'min' }, { type: 'max' }],
            color: { argb: 'FF00FF00' },
            ...Object.fromEntries(Object.keys(barDefaults).map((key) => [key, value])),
          },
        ],
      }),
    (sheet) => {
      const [rule] = sheet.conditionalFormattings[0].rules;
      return Object.entries(barDefaults).map(([key, fallback]) => rule[key] ?? fallback);
    },
    // With a gradient, ExcelJS writes no extension, so it also loses the border.
    value === null
      ? Object.values(barDefaults)
      : value === 1
        ? [true, true, true, true]
        : undefined,
  );
  add(
    `icon set flags ${value}`,
    (sheet) =>
      sheet.addConditionalFormatting({
        ref: 'A1:A3',
        rules: [
          {
            type: 'iconSet',
            iconSet: '3Arrows',
            cfvo: [0, 33, 67].map((n) => ({ type: 'percent', value: n })),
            reverse: value,
            showValue: value,
            custom: value === 1 ? 0 : value,
          },
        ],
      }),
    (sheet) => {
      const [rule] = sheet.conditionalFormattings[0].rules;
      return [rule.reverse ?? false, rule.showValue ?? true];
    },
    value === null ? [false, true] : undefined,
  );
}

// Pictures.
const picture = (name, range, differs) =>
  add(
    `image ${name}`,
    (sheet, book) =>
      sheet.addImage(book.addImage({ extension: 'png', buffer: Buffer.from([1, 2, 3]) }), range),
    (sheet) =>
      sheet.getImages().map(({ range }) =>
        ['tl', 'br'].map((key) => {
          const anchor = range[key];
          return anchor ? [anchor.nativeCol, anchor.nativeRow] : null;
        }),
      ),
    differs,
  );
const corners = { tl: { col: 1, row: 1 }, br: { col: 4, row: 5 } };
picture('null link and position', { ...corners, hyperlinks: null, editAs: null });
// ExcelJS places a corner address one cell further than the same range string.
picture('address corners', { tl: 'B2', br: 'D5' }, [
  [
    [1, 1],
    [4, 5],
  ],
]);
picture('range string', 'B2:D5');

styled('fill without pattern', (cell) => {
  cell.fill = { type: 'pattern', fgColor: { argb: 'FFFF0000' } };
});

for (const { name, build, read, differs } of cases) {
  const expected = await run(ExcelJS, { build, read }).catch((e) => {
    console.log(name);
    throw e;
  });
  const actual = await run(ExcelTS, { build, read });
  if (differs === undefined) assert.deepStrictEqual(actual, expected, name);
  else {
    assert.deepStrictEqual(actual, differs, name);
    assert.notDeepStrictEqual(expected, differs, `${name} no longer differs`);
  }
}

// Streaming writer options.
async function streamed(library, options) {
  const sink = new PassThrough();
  const chunks = [];
  sink.on('data', (chunk) => chunks.push(chunk));
  const ended = once(sink, 'end');
  const book = new library.stream.xlsx.WorkbookWriter({ stream: sink, ...options });
  const sheet = book.addWorksheet('S');
  sheet.getCell('A1').value = 'text';
  sheet.getCell('A1').font = { bold: true };
  await book.commit();
  await ended;
  const copy = new ExcelJS.Workbook();
  await copy.xlsx.load(Buffer.concat(chunks));
  const { value, font } = copy.getWorksheet('S').getCell('A1');
  return [value, font?.bold ?? false, copy.creator, copy.lastModifiedBy];
}
const writers = [
  { useStyles: null, useSharedStrings: null, zip: null, creator: null, created: null },
  { useStyles: 1, useSharedStrings: 1, lastModifiedBy: 0, lastPrinted: null, modified: null },
  { creator: 2024 },
];
for (const options of writers)
  assert.deepStrictEqual(
    await streamed(ExcelTS, options),
    await streamed(ExcelJS, options),
    JSON.stringify(options),
  );
console.log(`${cases.length + writers.length} loose inputs checked`);
