// Loose JavaScript input that ExcelJS 4.4.0 accepts.
import assert from 'node:assert/strict';
import test from 'node:test';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from 'excelts';

async function save(fill, streaming = false) {
  const book = streaming ? new stream.xlsx.WorkbookWriter({ useStyles: true }) : new Workbook();
  const sheet = book.addWorksheet('S');
  await fill(sheet, book);
  if (streaming) await book.commit();
  const bytes = streaming ? book.stream.read() : await book.xlsx.writeBuffer();
  const files = unzipSync(bytes);
  const part = (name) => (files[name] ? strFromU8(files[name]) : '');
  return { sheet, bytes, part, xml: part('xl/worksheets/sheet1.xml') };
}
const load = async (bytes) => (await new Workbook().xlsx.load(bytes)).getWorksheet('S');

test('formulas drop a leading equals sign and empty formulas keep their result', async () => {
  const { sheet, xml, bytes } = await save((sheet) => {
    sheet.getCell('A1').value = { formula: ' = B1+1', result: 2 };
    sheet.getCell('A2').value = { formula: '', result: 3 };
    sheet.getCell('A3').value = { formula: null };
    sheet.getCell('A4').value = { formula: undefined, result: 'x' };
    sheet.getCell('A5').value = { formula: '=1', result: NaN };
    sheet.addRow([{ formula: '=A1' }]);
    sheet.fillFormula('C1:C2', '=A1*2');
    sheet.getCell('D1').model = {
      address: 'D1',
      type: 6,
      formula: '=A1',
    };
  });
  assert.equal(sheet.getCell('A1').formula, 'B1+1');
  assert.deepEqual(sheet.getCell('A2').value, 3);
  assert.equal(sheet.getCell('A3').value, null);
  assert.equal(sheet.getCell('A4').value, 'x');
  assert.deepEqual(sheet.getCell('A5').value, { formula: '1' });
  assert.equal(sheet.getCell('A6').formula, 'A1');
  assert.equal(sheet.getCell('C1').formula, 'A1*2');
  assert.equal(sheet.getCell('D1').formula, 'A1');
  assert.doesNotMatch(xml, /<f[^>]*>=|NaN/);
  assert.equal((await load(bytes)).getCell('C2').formula, 'A2*2');
  assert.throws(() => (sheet.getCell('A1').value = { formula: '==1' }), RangeError);
  assert.throws(() => (sheet.getCell('A1').value = { formula: 'A1', result: Infinity }), TypeError);
  assert.throws(() => sheet.fillFormula('E1:E2', '='), RangeError);
});

test('table column formulas drop a leading equals sign', async () => {
  const { part } = await save((sheet) =>
    sheet.addTable({
      name: 'T',
      ref: 'A1',
      totalsRow: true,
      columns: [
        { name: 'a', calculatedColumnFormula: '=1+2' },
        { name: 'b', totalsRowFunction: 'custom', totalsRowFormula: ' =SUM(T[a])' },
      ],
      rows: [[1, 2]],
    }),
  );
  const table = part('xl/tables/table1.xml');
  assert.match(table, /<calculatedColumnFormula>1\+2</);
  assert.match(table, /<totalsRowFormula>SUM\(T\[a\]\)</);
});

test('dates outside 1900 to 9999 keep their serial in both date systems', async () => {
  const dates = ['1850-01-01T12:00:00Z', '1899-12-29T00:00:00Z', '+012000-02-01T00:00:00Z'];
  for (const date1904 of [false, true])
    for (const streaming of [false, true]) {
      const { bytes, xml } = await save((sheet, book) => {
        if (!streaming) book.properties.date1904 = date1904;
        sheet.addRow(dates.map((date) => new Date(date))).commit();
      }, streaming);
      if (streaming && date1904) continue;
      if (!date1904) assert.match(xml, /<v>-18261.5<\/v>|<v>-18260.5<\/v>|<v>-18259.5<\/v>/);
      const row = (await load(bytes)).getRow(1);
      assert.deepEqual(
        row.values.slice(1),
        dates.map((date) => new Date(date)),
      );
    }
  // January and February 1900 keep Excel's calendar.
  const { xml } = await save((sheet) => {
    sheet.addRow([new Date('1900-01-01Z'), new Date('1900-02-28Z'), new Date('1900-03-01Z')]);
    sheet.getCell('D1').value = new Date('1899-12-30T12:00:00Z');
  });
  assert.deepEqual(xml.match(/<v>[^<]*/g), ['<v>1', '<v>59', '<v>61', '<v>0.5']);
  const book = new Workbook();
  assert.throws(() => (book.addWorksheet('S').getCell('A1').value = new Date(NaN)), RangeError);
});

test('half a surrogate pair is written as U+FFFD', async () => {
  for (const streaming of [false, true]) {
    const { bytes } = await save((sheet) => {
      sheet.getCell('A1').value = 'a\ud800';
      sheet.getCell('B1').value = { richText: [{ text: '\udc00b' }] };
      sheet.getCell('C1').value = 1;
      sheet.getCell('C1').note = 'n\ud800';
      sheet.headerFooter.oddHeader = 'h\udc00';
      sheet.getRow(1).commit();
    }, streaming);
    const copy = await load(bytes);
    assert.equal(copy.getCell('A1').value, 'a\ufffd');
    assert.equal(copy.getCell('B1').text, '\ufffdb');
    assert.equal(copy.getCell('C1').note, 'n\ufffd');
    assert.equal(copy.headerFooter.oddHeader, 'h\ufffd');
  }
  assert.throws(() => new Workbook().addWorksheet('a\ud800'));
});

test('links without a label, target or tooltip are completed', async () => {
  const url = 'https://example.com/';
  const { sheet, bytes } = await save((sheet) => {
    sheet.addRow([
      { hyperlink: url },
      { text: '', hyperlink: url },
      { text: 'a', hyperlink: '' },
      { text: 7, hyperlink: null },
      { text: 'c', hyperlink: url, tooltip: null },
      { hyperlink: undefined },
      { formula: '1', hyperlink: '', tooltip: null },
      { richText: [{ text: 5 }] },
    ]);
  });
  assert.deepEqual(sheet.getRow(1).values.slice(1, 6), [
    { text: url, hyperlink: url },
    { text: '', hyperlink: url },
    'a',
    7,
    { text: 'c', hyperlink: url },
  ]);
  assert.equal(sheet.getCell('F1').value, null);
  assert.deepEqual(sheet.getCell('G1').value, { formula: '1' });
  assert.equal(sheet.getCell('H1').text, '5');
  assert.equal((await load(bytes)).getCell('H1').text, '5');
});

test('styles accept unset components, converted settings and dropped tokens', async () => {
  const input = {
    alignment: { vertical: 'center', wrapText: 1, indent: '1', textRotation: 255 },
    border: { top: { style: 'none' }, bottom: null },
    fill: { pattern: 'solid' },
    font: { size: '12', bold: 1, italic: 0, name: null, underline: 'wavy', color: null },
    numFmt: null,
    protection: { locked: 0, hidden: null },
  };
  const { sheet, part, bytes } = await save((sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').style = input;
    sheet.getCell('B1').value = 2;
    sheet.getCell('B1').style = null;
    sheet.getCell('C1').value = 3;
    sheet.getCell('C1').numFmt = 2;
  });
  // The live record keeps the caller's object.
  assert.equal(sheet.getCell('A1').style, input);
  assert.equal(sheet.getCell('A1').alignment.vertical, 'center');
  assert.deepEqual(sheet.getCell('B1').style, {});
  const styles = part('xl/styles.xml');
  assert.doesNotMatch(styles, /vertical=|"none"\/><(left|top)|wavy|textRotation|null|undefined/);
  const loaded = await load(bytes);
  assert.deepEqual(loaded.getCell('A1').font, { size: 12, bold: true });
  assert.deepEqual(loaded.getCell('A1').alignment, { wrapText: true, indent: 1 });
  assert.deepEqual(loaded.getCell('A1').protection, { locked: false, hidden: false });
  assert.equal(loaded.getCell('A1').fill, undefined);
  assert.equal(loaded.getCell('C1').numFmt, '2');
  for (const bad of [
    { border: { top: { style: 'solid' } } },
    { font: { color: { argb: '#FF0000' } } },
    { font: { bold: 'yes' } },
    { font: { size: 'big' } },
    { alignment: { indent: 251 } },
    { fill: { type: 'pattern', pattern: 'checker' } },
  ])
    assert.throws(() => (sheet.getCell('D1').style = bad), undefined, JSON.stringify(bad));
});

test('rows and columns accept unset and converted settings', async () => {
  const { sheet, xml, bytes } = await save((sheet) => {
    sheet.getCell('A1').value = 1;
    const row = sheet.getRow(1);
    row.height = '20';
    row.hidden = 1;
    row.outlineLevel = null;
    sheet.getRow(2).height = 0;
    sheet.getRow(2).height = null;
    const column = sheet.getColumn(1);
    column.width = '12';
    column.hidden = null;
    column.outlineLevel = '1';
    sheet.getColumn(2).width = null;
  });
  assert.equal(sheet.getRow(1).height, 20);
  assert.equal(sheet.getRow(1).hidden, true);
  assert.equal(sheet.getRow(2).height, undefined);
  assert.equal(sheet.getColumn(1).width, 12);
  assert.equal(sheet.getColumn(2).width, undefined);
  assert.doesNotMatch(xml, /null|NaN|ht="0"/);
  const loaded = await load(bytes);
  assert.equal(loaded.getRow(1).height, 20);
  assert.equal(loaded.getColumn(1).outlineLevel, 1);
  for (const change of [
    () => (sheet.getRow(1).height = -1),
    () => (sheet.getRow(1).height = NaN),
    () => (sheet.getRow(1).height = Infinity),
    () => (sheet.getRow(1).outlineLevel = 8),
    () => (sheet.getRow(1).hidden = 'yes'),
    () => (sheet.getColumn(1).width = 256),
    () => (sheet.getColumn(1).width = 'wide'),
  ])
    assert.throws(change);
});

test('columns accept any header, numeric keys and repeated keys', async () => {
  const date = new Date('2024-05-01T00:00:00Z');
  const rich = { richText: [{ text: 'Bold', font: { bold: true } }] };
  const { sheet, bytes } = await save((sheet) => {
    sheet.columns = [
      { header: 2024, key: 2024 },
      { header: date, key: '' },
      { header: rich, key: null },
      { header: null, key: 'same' },
      { header: [1, 'two'], key: 'same' },
    ];
    sheet.addRow({ 2024: 'year', same: 'last' });
  });
  assert.equal(sheet.getColumn(1).key, '2024');
  assert.equal(sheet.getColumn(2).key, undefined);
  assert.equal(sheet.getColumnKey('same'), sheet.getColumn(5));
  assert.equal(sheet.getColumn(2).header, date);
  const loaded = await load(bytes);
  assert.deepEqual(loaded.getRow(1).values.slice(1), [2024, loaded.getCell('B1').value, rich, , 1]);
  assert.equal(loaded.getCell('E2').value, 'two');
  assert.equal(loaded.getCell('A3').value, 'year');
  assert.equal(loaded.getCell('E3').value, 'last');
  sheet.getColumn(1).key = 'same';
  assert.equal(sheet.getColumnKey('same'), sheet.getColumn(1));
  assert.equal(sheet.getColumnKey('2024'), undefined);
  for (const column of [
    { header: NaN },
    { header: Infinity },
    { key: {} },
    { key: NaN },
    { key: false },
  ])
    assert.throws(() => (sheet.columns = [column]), undefined, JSON.stringify(column));
});

test('protection needs no password and a null filter clears it', async () => {
  for (const streaming of [false, true]) {
    const { xml } = await save((sheet) => {
      const done = [
        sheet.protect(),
        sheet.protect(undefined, { sort: 1, objects: 0, spinCount: '5', autoFilter: null }),
      ];
      sheet.addRow([1]).commit?.();
      return Promise.all(done);
    }, streaming);
    assert.match(xml, /<sheetProtection sheet="1"[^>]*sort="0"/);
    assert.doesNotMatch(xml, /hashValue|null/);
  }
  const { sheet, xml } = await save((sheet) => {
    sheet.addRow(['a']);
    sheet.autoFilter = 'A1:A2';
    sheet.autoFilter = null;
  });
  assert.equal(sheet.autoFilter, undefined);
  assert.doesNotMatch(xml, /autoFilter/);
  await assert.rejects(sheet.protect(42), TypeError);
  await assert.rejects(sheet.protect('', { sort: 2 }), TypeError);
});

test('views and page setup accept unset and converted settings', async () => {
  const views = [
    { state: 'frozen', ySplit: '1', topLeftCell: 'A1', showGridLines: 0, zoomScale: '90' },
    { state: 'bogus', style: 'normal', activeCell: '', zoomScale: 0, tabSelected: null },
  ];
  const margins = { left: '0.1', right: null };
  const { sheet, xml } = await save((sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.views = views;
    Object.assign(sheet.pageSetup, {
      paperSize: '9',
      fitToPage: 1,
      fitToHeight: null,
      orientation: null,
      scale: null,
      errors: 'bogus',
      cellComments: 'none',
      horizontalCentered: 1,
      margins,
    });
    sheet.headerFooter = { differentFirst: 1, firstHeader: 'x', oddHeader: 5 };
  });
  // The live records keep the caller's objects and values.
  assert.equal(sheet.views, views);
  assert.equal(sheet.pageSetup.margins, margins);
  assert.equal(sheet.pageSetup.paperSize, '9');
  assert.match(xml, /ySplit="1" topLeftCell="A2"/);
  assert.match(xml, /zoomScale="90"/);
  assert.match(xml, /left="0.1" right="0.7"/);
  assert.match(xml, /paperSize="9"/);
  assert.match(xml, /differentFirst="1"/);
  assert.doesNotMatch(xml, /bogus|null|undefined|oddHeader/);
  for (const bad of [
    { zoomScale: 5 },
    { zoomScale: 85.5 },
    { state: 'frozen', ySplit: -1 },
    { state: 'frozen', ySplit: 1, style: 'pageLayout' },
    { activeCell: 'A1:B2' },
  ])
    assert.throws(() => sheet.workbook.addWorksheet(undefined, { views: [bad] }));
  for (const pageSetup of [
    { scale: 5 },
    { horizontalDpi: -1 },
    { orientation: 'Landscape' },
    { cellComments: 'asDisplyed' },
    { fitToHeight: false },
  ])
    assert.throws(() => sheet.workbook.addWorksheet(undefined, { pageSetup }));
});

test('sheet properties, validation and conditional rules accept loose settings', async () => {
  const rule = {
    type: 'list',
    formulae: ['"a"'],
    operator: null,
    allowBlank: 1,
    showErrorMessage: null,
    error: 5,
    prompt: null,
  };
  const { sheet, xml } = await save((sheet) => {
    sheet.properties.tabColor = null;
    Object.assign(sheet.properties, {
      defaultRowHeight: '20',
      defaultColWidth: null,
      outlineProperties: null,
      outlineLevelRow: null,
    });
    sheet.getCell('A1').dataValidation = rule;
    sheet.getCell('A2').dataValidation = rule;
    sheet.getCell('A2').dataValidation = null;
    sheet.addConditionalFormatting({
      ref: 'B1:B3',
      rules: [{ type: 'top10', priority: '2', rank: '3', percent: 0, stopIfTrue: null }],
    });
  });
  assert.equal(sheet.getCell('A1').dataValidation, rule);
  assert.equal(sheet.getCell('A2').dataValidation, undefined);
  assert.match(xml, /defaultRowHeight="20"/);
  assert.match(xml, /allowBlank="1"[^>]*error="5"/);
  assert.match(xml, /priority="2"[^>]*rank="3"/);
  assert.doesNotMatch(xml, /null|undefined|defaultColWidth|tabColor|stopIfTrue/);
  for (const properties of [{ outlineLevelCol: 9 }, { defaultRowHeight: -1 }, { tabColor: 1 }])
    assert.throws(() => sheet.workbook.addWorksheet(undefined, { properties }));
});

test('text in place of a color record means an automatic color', async () => {
  const { sheet, part } = await save((sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').font = { color: 'FF0000', bold: true };
    sheet.getCell('A1').font.italic = true;
    sheet.getCell('B1').value = { richText: [{ text: 'x', font: { color: '#00FF00' } }] };
    sheet.getCell('A2').fill = { type: 'pattern', pattern: 'solid', fgColor: 'FFFF00' };
    sheet.getCell('A3').border = { top: { style: 'thin', color: 'red' } };
    sheet.properties.tabColor = 'FF0000';
  });
  assert.equal(sheet.getCell('A1').font.color, 'FF0000');
  const styles = part('xl/styles.xml');
  assert.match(styles, /<b\/><i\/><color auto="1"\/>/);
  assert.match(styles, /<fgColor auto="1"\/>/);
  assert.match(styles, /<top style="thin"><color auto="1"\/><\/top>/);
  assert.match(part('xl/worksheets/sheet1.xml'), /<tabColor auto="1"\/>/);
  assert.match(part('xl/sharedStrings.xml'), /<color auto="1"\/>/);
});

test('tables accept a range ref, loose flags and any theme name', async () => {
  const table = (name, ref, extra) => ({
    name,
    ref,
    columns: [{ name: ' ', filterButton: null }, { name: 'B' }],
    rows: [[1, 2]],
    ...extra,
  });
  const { sheet, part, bytes } = await save((sheet) => {
    sheet.addTable(
      table('Ta', 'A1:B3', { totalsRow: 0, style: { theme: 'Brand & <co>', showRowStripes: 1 } }),
    );
    sheet.addTable(table('Tb', 'D1', { headerRow: null, totalsRow: null, style: { theme: '' } }));
    sheet.addTable(table('Tc', 'G1', { headerRow: 1, totalsRow: 1 }));
  });
  assert.match(part('xl/tables/table1.xml'), /ref="A1:B2"/);
  assert.match(part('xl/tables/table1.xml'), /name="Brand &amp; &lt;co&gt;".*showRowStripes="1"/);
  assert.match(part('xl/tables/table2.xml'), /headerRowCount="0"/);
  assert.match(part('xl/tables/table2.xml'), /<tableStyleInfo showFirstColumn="0"/);
  assert.match(part('xl/tables/table3.xml'), /totalsRowCount="1"/);
  assert.equal(sheet.getTable('Tb').headerRow, false);
  assert.ok((await load(bytes)).getTable('Ta'));
  for (const extra of [{ style: { theme: 5 } }, { headerRow: 'yes' }, { ref: 'A1:' }])
    assert.throws(() => sheet.addTable(table('Td', 'J1', extra)));
});

test('a pattern fill without a pattern keeps its colors', async () => {
  const fill = { type: 'pattern', fgColor: { argb: 'FFFF0000' } };
  const { part, bytes } = await save((sheet) => {
    sheet.getCell('A1').value = 1;
    sheet.getCell('A1').fill = fill;
    sheet.getCell('B1').value = 2;
    sheet.getCell('B1').fill = { type: 'pattern' };
    for (const pattern of [null, ''])
      assert.throws(
        () => (sheet.getCell('C1').fill = { ...fill, pattern }),
        /Invalid fill pattern/,
      );
  });
  assert.match(part('xl/styles.xml'), /<patternFill><fgColor rgb="FFFF0000"\/><\/patternFill>/);
  const loaded = await load(bytes);
  assert.deepEqual(loaded.getCell('A1').fill, fill);
  assert.equal(loaded.getCell('B1').fill, undefined);
});

test('the automatic flag of a color takes a numeric string', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').font = { color: { auto: '0' } };
  sheet.addConditionalFormatting({
    ref: 'A1:A3',
    rules: [{ type: 'dataBar', axisColor: { auto: '1' } }],
  });
  const loaded = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(loaded.getWorksheet().getCell('A1').font.color, { auto: false });
  const [rule] = loaded.getWorksheet().conditionalFormattings[0].rules;
  assert.deepEqual(rule.axisColor, { auto: true });
  assert.throws(() => (sheet.getCell('A2').font = { color: { auto: 'yes' } }), TypeError);
});
