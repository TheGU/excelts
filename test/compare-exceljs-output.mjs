#!/usr/bin/env node
// Open workbooks that ExcelJS 4.4.0 writes with both ExcelTS readers, compare
// what each library reads from the same bytes and reopen the copy in ExcelJS.
// Usage: node test/compare-exceljs-output.mjs /tmp/excelts-reference
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { PassThrough, Readable } from 'node:stream';
import { buffer } from 'node:stream/consumers';

const prefix = process.argv[2];
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const { default: ExcelTS } = await import('@thegu/excelts');

const png = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==',
  'base64',
);
const day = (year, month, date) => new Date(Date.UTC(year, month - 1, date));

// Column C adds columns A and B through one shared formula in rows 2 to 7.
function shared(sheet) {
  sheet.addRow(['a', 'b', 'sum']);
  for (let row = 2; row <= 7; row++) sheet.addRow([row, row * 10]);
  sheet.fillFormula('C2:C7', 'A2+B2', [22, 33, 44, 55, 66, 77]);
  sheet.addRow(['end']);
}
function table(sheet, name, address, options = {}) {
  sheet.addTable({
    name,
    ref: address,
    columns: [
      { name: 'Item', totalsRowLabel: 'Total', filterButton: true },
      { name: 'Count', totalsRowFunction: 'sum' },
    ],
    rows: [
      ['nuts', 3],
      ['bolts', 4],
    ],
    ...options,
  });
}
// The usual recipe for copying a sheet, which ExcelJS has no method for.
function copySheet(book, sheet, name) {
  const copy = book.addWorksheet(name);
  copy.model = { ...sheet.model, name, id: copy.id };
  copy.name = name;
  return copy;
}
const expression = (formula, style = { font: { bold: true } }) => ({
  type: 'expression',
  formulae: [formula],
  style,
});

/** Each entry fills the first sheet of a new workbook, or writes its own bytes. */
const files = {
  'formulas with an equals sign'(sheet) {
    sheet.addRow([1, 2, { formula: '=A1+B1', result: 3 }, { formula: '=SUM(A1:B1)' }]);
    sheet.getCell('A2').value = { formula: '= A1', result: 1 };
    sheet.getCell('B2').value = { formula: 'IF(A1="=","=1",2)', result: 2 };
    sheet.fillFormula('D2:D4', '=A2*2', [2, 0, 0]);
  },
  'numbers that are not finite'(sheet) {
    sheet.addRow([NaN, Infinity, -Infinity, 0 / 0, 1]);
    sheet.addRow([
      { formula: 'A1/0', result: NaN },
      { formula: 'B1*1', result: Infinity },
    ]);
    sheet.getCell('A3').value = NaN;
    sheet.getCell('A3').numFmt = '0.00';
    sheet.fillFormula('C2:C3', 'A2', [NaN, 1]);
  },
  'dates without a time value'(sheet) {
    sheet.addRow([new Date(NaN), day(2024, 2, 29), new Date('no date')]);
    sheet.getCell('A2').value = { formula: 'TODAY()', result: new Date(NaN) };
    sheet.getCell('B2').value = { formula: 'B1+1', result: day(2024, 3, 1) };
    sheet.getCell('C2').value = NaN;
    sheet.getCell('C2').numFmt = 'yyyy-mm-dd';
  },
  'links without a target or text'(sheet) {
    sheet.addRow([1]);
    sheet.getCell('A1').value = { text: 'none', hyperlink: null };
    sheet.getCell('A2').value = { text: 'empty', hyperlink: '' };
    sheet.getCell('A3').value = { text: null, hyperlink: 'https://example.org/' };
    sheet.getCell('A4').value = { text: '', hyperlink: 'https://example.org/a' };
    sheet.getCell('A5').value = { text: 'undefined', hyperlink: undefined };
  },
  'links with odd targets'(sheet) {
    const targets = [
      "#'Other sheet'!A1",
      '#Sheet!B2',
      'mailto:a@example.org?subject=a b&body="c"',
      'https://example.org/?q=ä ö&r=<x>',
      'file with spaces.xlsx',
      '\\\\server\\share\\book.xlsx',
      'not a link',
    ];
    for (const hyperlink of targets)
      sheet.addRow([{ text: 'to ' + hyperlink, hyperlink, tooltip: 'Tip & more' }]);
  },
  'rows inserted into a shared formula'(sheet) {
    shared(sheet);
    sheet.insertRow(4, [99, 1]);
  },
  'rows inserted into and removed from shared formulas'(sheet) {
    shared(sheet);
    sheet.spliceRows(6, 1);
    sheet.insertRows(5, [[1], [2], [3]]);
  },
  'rows duplicated in a shared formula'(sheet) {
    shared(sheet);
    sheet.duplicateRow(2, 1, true);
    sheet.duplicateRow(5, 2, true);
  },
  'columns inserted before a value next to a shared formula'(sheet) {
    shared(sheet);
    sheet.spliceColumns(4, 0, ['x', 'y'], ['z']);
  },
  'a follower copied outside the shared range'(sheet) {
    shared(sheet);
    sheet.getCell('C12').value = { sharedFormula: 'C2', result: 5 };
    sheet.getCell('E3').value = { sharedFormula: 'C2', result: 6 };
  },
  'row values copied with their formulas'(sheet) {
    shared(sheet);
    sheet.addRow(sheet.getRow(3).values);
    sheet.getRow(4).getCell(3).value = 5;
  },
  'array formulas after inserted rows'(sheet) {
    sheet.addRow([1, 2]);
    sheet.addRow([3, 4]);
    sheet.fillFormula('D1:D2', 'A1:A2*B1:B2', [2, 12], 'array');
    sheet.getCell('E2').value = {
      formula: 'SUM(A1:A2)',
      result: 4,
      shareType: 'array',
      ref: 'E2',
    };
    sheet.insertRow(1, ['top']);
  },
  'rows inserted into merged cells'(sheet) {
    for (let row = 1; row <= 8; row++) sheet.addRow([row, 'b' + row, 'c' + row]);
    sheet.mergeCells('A2:A3');
    sheet.mergeCells('B4:C6');
    sheet.insertRow(3, ['new', 'row']);
  },
  'rows spliced around merged cells'(sheet) {
    for (let row = 1; row <= 8; row++) sheet.addRow([row, 'b' + row]);
    sheet.mergeCells('A5:B6');
    sheet.spliceRows(2, 2);
    sheet.spliceRows(1, 0, ['first'], ['second']);
  },
  'merged cells with values and styles'(sheet) {
    sheet.getCell('A1').value = 'keep';
    sheet.getCell('B2').value = 'drop';
    sheet.getCell('B2').font = { italic: true };
    sheet.mergeCells('A1', 'C3');
    sheet.mergeCells(5, 1, 5, 4);
    sheet.getCell('C5').value = 'through a follower';
    sheet.mergeCells('F1:F2');
    sheet.unMergeCells('F1');
    sheet.mergeCellsWithoutStyle('H1:I1');
  },
  'tables after inserted rows'(sheet) {
    table(sheet, 'Stock', 'A3', { totalsRow: true });
    sheet.insertRow(1, ['title']);
    sheet.insertRow(2, []);
  },
  'tables with odd headers and names'(sheet) {
    table(sheet, 'My Stock-1', 'A1', {
      displayName: 'Stock 1',
      columns: [{ name: 2024 }, { name: 'a <b> & "c"' }],
    });
    table(sheet, 'T2', 'E2', { headerRow: false, style: { theme: null, showRowStripes: true } });
    table(sheet, 'T3', 'H2', { columns: [{ name: 'x' }, { name: 'x' }] });
  },
  'tables with edits after commit'(sheet) {
    table(sheet, 'Stock', 'B2', { totalsRow: true });
    const found = sheet.getTable('Stock');
    found.addRow(['washers', 5]);
    found.removeRows(0, 1);
    found.commit();
    sheet.getCell('C3').value = 40;
  },
  'duplicated sheets'(sheet, book) {
    shared(sheet);
    sheet.getCell('A10').value = { text: 'site', hyperlink: 'https://example.org/' };
    sheet.getCell('A11').value = { richText: [{ text: 'a' }, { font: { bold: true }, text: 'b' }] };
    sheet.getColumn(2).width = 30;
    sheet.getCell('A1').note = 'Note';
    copySheet(book, sheet, 'Copy');
    copySheet(book, sheet, 'Copy 2').getCell('A2').value = 'changed';
  },
  'duplicated sheets with merged cells'(sheet, book) {
    sheet.addRow(['a', 'b', 'c']);
    sheet.mergeCells('A2:C3');
    const copy = copySheet(book, sheet, 'Copy');
    for (const range of sheet.model.merges) copy.mergeCells(range);
  },
  'empty and partial rich text'(sheet) {
    const fonts = [{}, undefined, { bold: true }, { size: 0, name: '' }, { color: {} }];
    sheet.getCell('A1').value = { richText: [] };
    sheet.getCell('A2').value = { richText: [{ text: '' }] };
    sheet.getCell('A3').value = { richText: [{ font: { bold: true }, text: '' }, { text: 'b' }] };
    sheet.getCell('A4').value = {
      richText: fonts.map((font, index) => ({ font, text: `${index} ` })),
    };
    sheet.getCell('A5').value = { formula: 'A3', result: 'b' };
  },
  'styles with odd values'(sheet) {
    const styles = [
      { font: { color: { argb: '#FF0000' }, size: 11.5, name: 'No such font', underline: 'none' } },
      { font: { color: { argb: 'red' }, vertAlign: 'superscript', scheme: 'none' } },
      { fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF00' } } },
      { fill: { type: 'pattern', pattern: 'none' } },
      { fill: { type: 'gradient', gradient: 'angle', degree: 0, stops: [] } },
      { border: { top: { style: 'solid' }, left: {}, diagonal: { up: true, style: 'thin' } } },
      { border: { bottom: { style: 'thin', color: { theme: 99 } } } },
      { alignment: { horizontal: 'middle', vertical: 'center', wrapText: 'yes', indent: -1 } },
      { alignment: { textRotation: 'vertical', readingOrder: 'rtl', shrinkToFit: true } },
      { alignment: { textRotation: 400 } },
      { numFmt: '' },
      { numFmt: '[$€-407] #,##0.00;[Red]"a;b"' },
      { protection: { locked: false, hidden: true } },
      { font: null, fill: undefined, border: {}, alignment: {} },
    ];
    styles.forEach((style, index) => {
      const cell = sheet.getCell(index + 1, 1);
      cell.value = index;
      Object.assign(cell, style);
    });
    sheet.getRow(20).font = { bold: true };
    sheet.getColumn(5).alignment = { wrapText: true };
  },
  'conditional rules of every type'(sheet) {
    for (let row = 1; row <= 5; row++) sheet.addRow([row, 'text ' + row, day(2024, 1, row)]);
    const style = { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFF0000' } } };
    const rules = [
      { type: 'expression', formulae: ['MOD(A1,2)=0'], style },
      { type: 'cellIs', operator: 'between', formulae: [1, 3], style },
      { type: 'top10', rank: 2, percent: false, bottom: true, style },
      { type: 'aboveAverage', aboveAverage: false, style },
      { type: 'containsText', operator: 'containsText', text: 'te"xt', style },
      { type: 'containsText', operator: 'containsBlanks', style },
      { type: 'timePeriod', timePeriod: 'lastWeek', style },
      {
        type: 'colorScale',
        cfvo: [{ type: 'min' }, { type: 'max' }],
        color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
      },
      {
        type: 'iconSet',
        iconSet: '3TrafficLights',
        cfvo: [0, 33, 67].map((value) => ({ type: 'percent', value })),
      },
      { type: 'dataBar', cfvo: [{ type: 'min' }, { type: 'max' }], color: { argb: 'FF0000FF' } },
    ];
    for (const rule of rules) sheet.addConditionalFormatting({ ref: 'A1:C5', rules: [rule] });
  },
  'conditional rules with sloppy input'(sheet) {
    sheet.addRow([1, 2, 3]);
    sheet.addConditionalFormatting({
      ref: 'A1:B2 D4',
      rules: [
        expression('=A1>1'),
        expression('TRUE', {}),
        { ...expression('A1<>""'), priority: 0 },
      ],
    });
    sheet.addConditionalFormatting({ ref: 'A1:B2', rules: [] });
    sheet.addConditionalFormatting({
      ref: 'A1',
      rules: [
        { type: 'containsText', operator: 'beginsWith', text: 'a', style: {} },
        {
          type: 'cellIs',
          operator: 'equal',
          formulae: ['"x"'],
          style: { font: { color: { argb: 'red' } } },
        },
      ],
    });
  },
  'validations with overlapping ranges'(sheet) {
    const list = { type: 'list', allowBlank: true, formulae: ['"One,Two"'] };
    sheet.dataValidations.add('A1:A20', list);
    sheet.dataValidations.add('A5:B10', { ...list, formulae: ['$D$1:$D$3'] });
    for (const address of ['A1', 'A2', 'C1', 'C2', 'D1', 'D2'])
      sheet.getCell(address).dataValidation = { ...list, formulae: ['"x,y"'] };
    sheet.addRow([1]);
  },
  'validations with odd settings'(sheet) {
    const rules = [
      {
        type: 'whole',
        operator: 'between',
        formulae: [1, 10],
        showErrorMessage: true,
        errorStyle: 'warning',
      },
      {
        type: 'date',
        operator: 'greaterThan',
        formulae: [day(2024, 1, 1)],
        showInputMessage: true,
      },
      { type: 'list', formulae: ['=$B$1:$B$3'], promptTitle: 'Pick <one>', prompt: 'a\nb' },
      { type: 'textLength', operator: 'lessThan', formulae: [15], error: 'x'.repeat(300) },
      { type: 'custom', allowBlank: false, formulae: ['=A5="x"'] },
      { type: 'decimal', formulae: [1.5] },
      { type: 'any', showInputMessage: true, prompt: 'Anything' },
      { type: 'list', formulae: ['"' + 'abc,'.repeat(100) + '"'] },
    ];
    rules.forEach((rule, index) => {
      sheet.getCell(index + 1, 1).value = index;
      sheet.getCell(index + 1, 1).dataValidation = rule;
    });
  },
  'images with odd anchors'(sheet, book) {
    const id = book.addImage({ buffer: png, extension: 'png' });
    const text = book.addImage({ base64: png.toString('base64'), extension: 'jpeg' });
    sheet.addRow(['images']);
    sheet.addImage(id, 'B2:D6');
    sheet.addImage(id, 'F1');
    sheet.addImage(id, { tl: { col: 1.5, row: 2.25 }, br: { col: 0, row: 0 } });
    sheet.addImage(text, { tl: { col: 0, row: 0 }, ext: { width: 0, height: 10.5 } });
    sheet.addImage(text, {
      tl: { col: 3, row: 3 },
      ext: { width: 20, height: 20 },
      hyperlinks: { hyperlink: 'https://example.org/', tooltip: 'Go' },
      editAs: 'absolute',
    });
    sheet.addBackgroundImage(id);
    book.addWorksheet('Same').addImage(id, 'A1:A1');
  },
  comments(sheet) {
    sheet.addRow([1, 2, 3, 4]);
    sheet.getCell('A1').note = 'plain';
    sheet.getCell('B1').note = '';
    sheet.getCell('C1').note = { texts: [] };
    sheet.getCell('D1').note = {
      texts: [{ font: { bold: true, size: 9 }, text: 'Author:' }, { text: '\nbody & <tag>' }],
      margins: { insetmode: 'custom', inset: [0.25, 0.25, 0.35, 0.35] },
      protection: { locked: 'False', lockText: 'False' },
      editAs: 'twoCells',
    };
    sheet.getCell('ZZ1000').note = 'far';
  },
  async 'protection without a password'(sheet, book) {
    sheet.addRow(['locked']);
    await sheet.protect();
    await book.addWorksheet('Empty').protect('', { selectLockedCells: false, sort: true });
    await book.addWorksheet('Secret').protect('secret', { spinCount: 10, formatCells: true });
    const open = book.addWorksheet('Open');
    await open.protect('x', { spinCount: 1 });
    open.unprotect();
  },
  'print settings'(sheet, book) {
    sheet.addRow([1, 2]);
    Object.assign(sheet.pageSetup, {
      paperSize: 9,
      orientation: 'landscape',
      fitToPage: true,
      fitToHeight: 0,
      scale: 1000,
      printArea: 'A1:B2&&A4:B5',
      printTitlesRow: '1:2',
      printTitlesColumn: 'A:B',
      margins: { left: 0.1, right: 0.1, top: 0, bottom: 0, header: 0, footer: 0 },
    });
    sheet.headerFooter.oddHeader = '&L&"Arial,Bold"Left & more&C&P of &N';
    sheet.headerFooter.evenFooter = '&Z&F';
    sheet.headerFooter.differentFirst = true;
    sheet.getRow(1).addPageBreak();
    const other = book.addWorksheet('This & <that>', { pageSetup: { printArea: 'A1' } });
    other.pageSetup.printTitlesRow = '1';
    other.pageSetup.margins = { left: 1 };
    other.addRow([1]);
  },
  'defined names with odd ranges'(sheet, book) {
    sheet.addRow([1, 2, 3]);
    book.addWorksheet("Bob's sheet").addRow([4]);
    sheet.getCell('A1').name = 'first';
    sheet.getCell('B1').names = ['second', 'both'];
    sheet.getCell('C3').name = 'both';
    sheet.getCell('D1').name = 'has-hyphen';
    const names = book.definedNames;
    names.add('Sheet!$A$1:$B$2', 'area');
    names.add("'Bob''s sheet'!$A$1", 'quoted');
    names.add('Sheet!A5', 'relative');
    names.add('Missing!$A$1', 'missing');
    names.add('Sheet!$A:$A', 'column');
  },
  'filters and views'(sheet, book) {
    sheet.addRow(['a', 'b', 'c']);
    sheet.addRow([1, 2, 3]);
    sheet.autoFilter = { from: { row: 1, column: 1 }, to: { row: 2, column: 3 } };
    sheet.views = [{ state: 'frozen', xSplit: 1, ySplit: 1, topLeftCell: 'G10', activeCell: 'A1' }];
    const split = book.addWorksheet('Split', {
      views: [{ state: 'split', xSplit: 1000, ySplit: 0, activePane: 'topRight', zoomScale: 5 }],
    });
    split.autoFilter = 'A1';
    split.addRow([1]);
    book.addWorksheet('Many', { views: [{ showGridLines: false }, { rightToLeft: true }, {}] });
    book.views = [{ x: 0, y: 0, width: 10000, height: 20000, firstSheet: 5, activeTab: 9 }];
  },
  'sheet names, states and settings'(sheet, book) {
    sheet.addRow([1]);
    book.addWorksheet('Übersicht 梅', {
      state: 'hidden',
      properties: { tabColor: { argb: 'FF' } },
    });
    book.addWorksheet('x'.repeat(31), { state: 'veryHidden' });
    const odd = book.addWorksheet('Outline', {
      properties: { outlineLevelCol: 1, defaultRowHeight: 0, defaultColWidth: 200, dyDescent: 55 },
    });
    odd.addRow([1]).outlineLevel = 9;
    odd.getRow(2).height = 500;
    odd.getRow(3).hidden = true;
    odd.columns = [{ width: 300, header: 'Wide' }, { width: -1 }, { width: 0, hidden: true }];
    odd.getColumn(16384).width = 5;
    book.addWorksheet();
  },
  'values of every type'(sheet, book) {
    sheet.addRow([true, false, 0, -0, 1e300, 1e-300, 0.1 + 0.2, Number.MAX_SAFE_INTEGER + 1]);
    sheet.addRow(Object.values(ExcelJS.ErrorValue).map((error) => ({ error })));
    sheet.addRow([null, undefined, '', ' ', '0012', 'TRUE', '=A1', '#N/A']);
    sheet.addRow([
      { formula: 'A1', result: false },
      { formula: 'B1', result: 0 },
    ]);
    sheet.addRow([
      { formula: 'C1', result: '' },
      { formula: 'D1', result: { error: '#N/A' } },
    ]);
    sheet.addRow([{ formula: 'E1' }, { formula: '', result: 5 }, { a: 1 }, [1, 2]]);
    sheet.getCell('XFD1048576').value = 'corner';
    book.calcProperties.fullCalcOnLoad = true;
  },
  'text with special characters'(sheet) {
    const texts = [
      ' lead and trail ',
      'two\nlines\r\nand\ttab',
      '\u0000\u0001\u001f',
      '_x0041_ _x000D_',
      '<b>&amp;</b> "quoted"',
      '😀 梅 \u200b \ufeff',
      'half \ud83d surrogate',
      ']]>',
      'x'.repeat(32_767),
    ];
    for (const text of texts) sheet.addRow([text, { richText: [{ text }] }]);
  },
  'dates in the 1904 system'(sheet, book) {
    book.properties.date1904 = true;
    sheet.addRow([
      day(1904, 1, 2),
      day(2024, 2, 29),
      new Date(Date.UTC(2024, 0, 1, 12, 30, 15, 500)),
    ]);
    sheet.addRow([{ formula: 'A1', result: day(1950, 6, 7) }]);
    sheet.getCell('B2').value = day(2000, 1, 1);
    sheet.getCell('B2').numFmt = '[h]:mm';
    sheet.getCell('C2').value = 0.5;
    sheet.getCell('C2').numFmt = 'hh:mm "Uhr"';
  },
  'columns with keys and styles'(sheet) {
    sheet.columns = [
      { header: 'Id', key: 'id', width: 10, style: { numFmt: '0.00' } },
      { header: ['Name', 'full'], key: 'name', style: { font: { bold: true } } },
      { header: 'When', key: 'when', style: { numFmt: 'yyyy-mm-dd' } },
    ];
    sheet.addRow({ id: 1, name: 'a', when: day(2024, 5, 6) });
    sheet.addRow({ id: '2', name: null, when: 45_000 });
    sheet.addRow({ id: 3, when: 'later', other: 1 }, 'i');
    sheet.getColumn('name').values = ['Name', , 'x', 'y'];
    sheet.spliceColumns(1, 1);
  },
  'document properties'(sheet, book) {
    sheet.addRow([1]);
    Object.assign(book, {
      creator: 'A & B <c>',
      lastModifiedBy: '',
      title: 'two\nlines',
      keywords: ['a', 'b'].join(', '),
      created: day(1999, 1, 1),
      modified: null,
      lastPrinted: null,
      company: '',
    });
  },
  'a workbook without sheets or cells'(sheet, book) {
    book.removeWorksheet(sheet.id);
    book.addWorksheet('Empty');
  },
};

// The streaming writer has its own serializers for the same content.
for (const useSharedStrings of [true, false])
  for (const useStyles of [true, false])
    files[`streamed rows, shared strings ${useSharedStrings}, styles ${useStyles}`] = () =>
      streamed({ useSharedStrings, useStyles }, (book) => {
        const sheet = book.addWorksheet('Sheet', { views: [{ state: 'frozen', ySplit: 1 }] });
        sheet.columns = [{ header: 'Id', width: 12 }, { header: 'Text' }];
        for (let row = 2; row <= 6; row++) {
          const line = sheet.addRow([
            row,
            row % 2 ? 'odd' : 'even',
            { formula: `=A${row}*2`, result: row * 2 },
          ]);
          line.getCell(1).numFmt = '0.00';
          if (row === 4) line.getCell(4).value = day(2024, 1, 1);
          line.commit();
        }
        sheet.addRow([NaN, '', null, undefined, true, { error: '#N/A' }]);
        sheet.addRow([{ richText: [{ text: 'r' }, { font: { bold: true }, text: 'b' }] }]);
        sheet.addRow([{ text: 'site', hyperlink: 'https://example.org/?a=1&b=2' }]).commit();
        sheet.getCell('B12').value = 'merged';
        sheet.mergeCells('B12:C13');
        sheet.getCell('A14').note = 'note';
        sheet.getCell('A14').dataValidation = { type: 'list', formulae: ['"a,b"'] };
        // ExcelJS cannot write a rule without its style table.
        if (useStyles)
          sheet.addConditionalFormatting({ ref: 'A2:A6', rules: [expression('A2>3')] });
        sheet.getCell('D15').value = {
          formula: 'A2',
          shareType: 'shared',
          ref: 'D15:D16',
          result: 2,
        };
        sheet.getCell('D16').value = { sharedFormula: 'D15', result: 3 };
        sheet.autoFilter = 'A1:B6';
        sheet.commit();
        book.addWorksheet("Second's", { state: 'hidden' }).addRow(['x']).commit();
      });
async function streamed(options, fill) {
  const output = new PassThrough();
  const bytes = buffer(output);
  const book = new ExcelJS.stream.xlsx.WorkbookWriter({ stream: output, ...options });
  fill(book);
  await book.commit();
  return bytes;
}

async function build(fill) {
  const book = new ExcelJS.Workbook();
  const bytes = await fill(book.addWorksheet('Sheet'), book);
  return bytes instanceof Uint8Array ? bytes : Buffer.from(await book.xlsx.writeBuffer());
}

// ExcelJS keeps a leading equals sign and numbers without a value, reads some
// empty strings as blank cells, and drops link tooltips and automatic colors.
function plain(value) {
  if (value === undefined || value === '') return null;
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  if (value instanceof Date) return Number.isNaN(+value) ? null : value;
  return value;
}
function content(cell, links) {
  const { value } = cell;
  if (cell.formula)
    return { formula: cell.formula.replace(/^\s*=/, ''), result: plain(cell.result) };
  if (value?.hyperlink !== undefined) {
    const { text, hyperlink } = value;
    // ExcelJS reads no link from a location without a relationship.
    const kept = links === 'external' ? !/^#[^#]/.test(hyperlink) : links;
    return kept ? { text: plain(text), hyperlink } : plain(text);
  }
  if (value?.richText)
    return value.richText.map(({ font: { color, ...font } = {}, text }) => {
      if (color && !color.auto) font.color = color;
      return { font, text };
    });
  // A follower that lost its master keeps the value it computed.
  return plain(value?.result ?? value);
}
function cells(rows, links) {
  const found = {};
  for (const row of rows)
    row.eachCell((cell) => {
      const value = cell.master === cell ? content(cell, links) : null;
      if (value !== null) found[cell.address] = value;
    });
  return found;
}
function document(book, links = true) {
  return book.worksheets.map((sheet) => {
    const rows = [];
    sheet.eachRow((row) => rows.push(row));
    return { name: sheet.name, merges: [...sheet.model.merges].sort(), cells: cells(rows, links) };
  });
}
async function readStream(bytes) {
  const sheets = [];
  const reader = new ExcelTS.stream.xlsx.WorkbookReader(Readable.from([bytes]), {
    styles: 'cache',
  });
  for await (const sheet of reader) {
    // Followers read their master while the rows go by.
    const found = {};
    for await (const row of sheet) Object.assign(found, cells([row], false));
    sheets.push({ id: sheet.id, name: sheet.name, cells: found });
  }
  return sheets;
}

const failures = [];
let checked = 0;
for (const [name, fill] of Object.entries(files)) {
  const check = async (step, action) => {
    try {
      return await action();
    } catch (error) {
      failures.push(`${name}: ${step}\n${error.stack}`);
    }
  };
  const bytes = await check('ExcelJS writes', () => build(fill));
  if (!bytes) continue;
  const reference = await check('ExcelJS reopens', () => new ExcelJS.Workbook().xlsx.load(bytes));
  if (!reference) continue;
  const expected = document(reference);
  const book = await check('document reader', () => new ExcelTS.Workbook().xlsx.load(bytes));
  if (book) {
    await check('document content', () => assert.deepEqual(document(book), expected));
    await check('copy', async () => {
      const copy = await new ExcelJS.Workbook().xlsx.load(await book.xlsx.writeBuffer());
      assert.deepEqual(document(copy), document(reference, 'external'));
    });
  }
  await check('streaming reader', async () => {
    const values = document(reference, false).map(({ name, cells }) => ({ name, cells }));
    const sheets = await readStream(bytes);
    const order = reference.worksheets.map((sheet) => sheet.name);
    sheets.sort((a, b) => order.indexOf(a.name) - order.indexOf(b.name));
    assert.deepEqual(
      sheets.map(({ name, cells }) => ({ name, cells })),
      values,
    );
  });
  checked++;
}
for (const failure of failures) console.error(failure);
assert.equal(failures.length, 0, `${failures.length} checks failed`);
console.log(`Verified ${checked} ExcelJS workbooks with both readers and their saved copies`);
