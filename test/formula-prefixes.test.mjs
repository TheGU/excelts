import test from 'node:test';
import assert from 'node:assert/strict';
import { PassThrough } from 'node:stream';
import { Workbook, stream } from '@thegu/excelts';
import { unzipSync, strFromU8 } from 'fflate';

// Excel stores functions added after 2007 with a prefix and shows #NAME?
// without it. ExcelJS 4.4.0 writes the text as given.
const unzip = (bytes) =>
  Object.fromEntries(
    Object.entries(unzipSync(new Uint8Array(bytes))).map(([name, data]) => [name, strFromU8(data)]),
  );
const formulas = (xml) =>
  [...xml.matchAll(/<(f|formula\d?|definedName|xm:f)\b[^>]*?(?:\/>|>([^<]*)<\/\1>)/g)].map((m) =>
    (m[2] ?? '').replaceAll('&quot;', '"').replaceAll('&apos;', "'"),
  );

const cases = [
  ['IFS(A1>0,1)', '_xlfn.IFS(A1>0,1)'],
  ['FILTER(A1:A3,A1:A3>0)', '_xlfn._xlws.FILTER(A1:A3,A1:A3>0)'],
  ['sort(A1:A3)+Sum(a1)', '_xlfn._xlws.sort(A1:A3)+Sum(a1)'],
  ['SUM(XLOOKUP(1,A:A,B:B),STDEV.S(A:A))', 'SUM(_xlfn.XLOOKUP(1,A:A,B:B),_xlfn.STDEV.S(A:A))'],
  ['CONCAT("IFS(",\'IFS(\'!A1,"a""MAXIFS(")', '_xlfn.CONCAT("IFS(",\'IFS(\'!A1,"a""MAXIFS(")'],
  ['_xlfn.IFS(A1,1)+_xlfn._xlws.SORT(A1:A3)', '_xlfn.IFS(A1,1)+_xlfn._xlws.SORT(A1:A3)'],
  // Excel also marks the parameters of LET and LAMBDA, in their own scope only.
  ['LET(x,1,x)+x', '_xlfn.LET(_xlpm.x,1,_xlpm.x)+x'],
  [
    'LET(Net, SUM(A1:A3,{1,2}), tax,net*0.1, "net"&NET+tax+Data!net+netto)',
    '_xlfn.LET(_xlpm.Net, SUM(A1:A3,{1,2}), _xlpm.tax,_xlpm.net*0.1, "net"&_xlpm.NET+_xlpm.tax+Data!net+netto)',
  ],
  [
    'LET(add,LAMBDA(a,b,a+b),SUM(add(1,2),a))',
    '_xlfn.LET(_xlpm.add,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b),SUM(_xlpm.add(1,2),a))',
  ],
  ['LAMBDA(_xlpm.n,_xlpm.n+1)(1)', '_xlfn.LAMBDA(_xlpm.n,_xlpm.n+1)(1)'],
  // A sheet can have the name of a parameter, also in a range of sheets or in another book.
  [
    'LET(Data,SUM(Data!A1:A3),Data*2+Data!Data)',
    '_xlfn.LET(_xlpm.Data,SUM(Data!A1:A3),_xlpm.Data*2+Data!Data)',
  ],
  [
    'LET(a,1,b,2,SUM(a:b!A1,[1]a!A1,[Book.xlsx]a:b!A1)+a+b)',
    '_xlfn.LET(_xlpm.a,1,_xlpm.b,2,SUM(a:b!A1,[1]a!A1,[Book.xlsx]a:b!A1)+_xlpm.a+_xlpm.b)',
  ],
  // The letters of a column are no parameter either.
  [
    'LET(a,SUM(A:A),b,$B$1+B$1,c,Data!$C:C,a+b*c+SUM(a:B1))',
    '_xlfn.LET(_xlpm.a,SUM(A:A),_xlpm.b,$B$1+B$1,_xlpm.c,Data!$C:C,_xlpm.a+_xlpm.b*_xlpm.c+SUM(_xlpm.a:B1))',
  ],
  // An error value can contain a parameter.
  [
    'LET(n,1,value,2,div,3,a,#DIV/0!/div,IF(n>value,#N/A/a,#VALUE!)+A1#+n)',
    '_xlfn.LET(_xlpm.n,1,_xlpm.value,2,_xlpm.div,3,_xlpm.a,#DIV/0!/_xlpm.div,IF(_xlpm.n>_xlpm.value,#N/A/_xlpm.a,#VALUE!)+A1#+_xlpm.n)',
  ],
  ["SUM(Table1[IFS(x)],Table1[[#This Row],[a']IFS(]])", null],
  ['IFS+MYIFS(1)+A.IFS(1)+ÄIFS(1)+Data!SORT(1)+IFS', null],
];

test('cell formulas get the stored prefix and stay stable', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  cases.forEach(([formula], i) => (sheet.getCell(i + 1, 4).value = { formula, result: 1 }));
  sheet.getCell('E1').value = { formula: 'IFNA(A1,0)', shareType: 'shared', ref: 'E1:E2' };
  sheet.getCell('E2').value = { sharedFormula: 'E1' };
  sheet.fillFormula('F1:F2', 'UNIQUE(A1:A2)', undefined, 'array');
  const bytes = await book.xlsx.writeBuffer();
  const expected = cases.map(([formula, stored]) => stored ?? formula);
  const written = formulas(unzip(bytes)['xl/worksheets/sheet1.xml']).map((text) =>
    text.replaceAll('&gt;', '>').replaceAll('&amp;', '&'),
  );
  for (const text of [...expected, '_xlfn.IFNA(A1,0)', '_xlfn.UNIQUE(A1:A2)'])
    assert.ok(written.includes(text), text);
  // The model keeps the caller's text. A loaded file keeps the stored text.
  assert.equal(sheet.getCell('D1').formula, 'IFS(A1>0,1)');
  const loaded = new Workbook();
  await loaded.xlsx.load(bytes);
  assert.equal(loaded.getWorksheet('Data').getCell('D1').formula, '_xlfn.IFS(A1>0,1)');
  const again = unzip(await loaded.xlsx.writeBuffer());
  assert.equal(
    again['xl/worksheets/sheet1.xml'].match(/<f\b.*?<\/f>/g).join(),
    unzip(bytes)
      ['xl/worksheets/sheet1.xml'].match(/<f\b.*?<\/f>/g)
      .join(),
  );
});

test('names, validations, conditional formats and table columns get the prefix', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = 1;
  sheet.getCell('B1').dataValidation = { type: 'custom', formulae: ['ISFORMULA(A1)'] };
  sheet.addConditionalFormatting({
    ref: 'C1:C3',
    rules: [
      { type: 'expression', formulae: ['XOR(A1,B1)'], style: {} },
      {
        type: 'colorScale',
        cfvo: [{ type: 'formula', value: 'MINIFS(A:A,B:B,1)' }, { type: 'max' }],
        color: [{ argb: 'FFFF0000' }, { argb: 'FF00FF00' }],
      },
    ],
  });
  sheet.addTable({
    name: 'T',
    ref: 'E1',
    totalsRow: true,
    columns: [
      { name: 'a', calculatedColumnFormula: 'DAYS(A1,B1)' },
      { name: 'b', totalsRowFunction: 'custom', totalsRowFormula: 'MAXIFS(E:E,F:F,1)' },
    ],
    rows: [[1, 2]],
  });
  const bytes = await book.xlsx.writeBuffer();
  const parts = unzip(bytes);
  const xml = parts['xl/worksheets/sheet1.xml'];
  assert.match(xml, /<formula1>_xlfn\.ISFORMULA\(A1\)<\/formula1>/);
  assert.match(xml, /<formula>_xlfn\.XOR\(A1,B1\)<\/formula>/);
  assert.match(xml, /val="_xlfn\.MINIFS\(A:A,B:B,1\)"/);
  assert.match(xml, /<f>_xlfn\.MAXIFS\(E:E,F:F,1\)<\/f>/);
  assert.match(parts['xl/tables/table1.xml'], />_xlfn\.DAYS\(A1,B1\)</);
  assert.match(parts['xl/tables/table1.xml'], />_xlfn\.MAXIFS\(E:E,F:F,1\)</);
});

test('defined name formulas get the prefix', async () => {
  const book = new Workbook();
  book.addWorksheet('Data');
  const model = book.model;
  model.definedNameFormulas = [{ name: 'Top', formula: 'TAKE(Data!A1:A3,1)' }];
  const copy = new Workbook();
  copy.model = model;
  const parts = unzip(await copy.xlsx.writeBuffer());
  assert.match(parts['xl/workbook.xml'], />_xlfn\.TAKE\(Data!A1:A3,1\)<\/definedName>/);
});

test('the streaming writer adds the prefix', async () => {
  const output = new PassThrough();
  const chunks = [];
  output.on('data', (chunk) => chunks.push(chunk));
  const book = new stream.xlsx.WorkbookWriter({ stream: output });
  const sheet = book.addWorksheet('Data');
  sheet.getCell('A1').value = { formula: 'SEQUENCE(3)' };
  sheet.getRow(1).commit();
  await book.commit();
  const parts = unzip(Buffer.concat(chunks));
  assert.match(parts['xl/worksheets/sheet1.xml'], /<f>_xlfn\.SEQUENCE\(3\)<\/f>/);
});
