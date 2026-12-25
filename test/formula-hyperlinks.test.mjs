import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, ValueType, FormulaType, stream } from 'excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const path = 'xl/worksheets/sheet1.xml';
const link = { hyperlink: 'https://example.test/?a=1&b=2', tooltip: 'Open & view' };
const day = new Date(Date.UTC(2024, 1, 29));

// ExcelJS 4.4.0 cannot write a linked formula. Replace linked text cells instead.
const cells = {
  A1: '<c r="A1"><f>1+2</f><v>3</v></c>',
  B1: '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f><v>6</v></c>',
  C1: '<c r="C1"><f t="array" ref="C1:C2">B1:B2</f><v>6</v></c>',
  D1: '<c r="D1"><f>1+1</f></c>',
  E1: '<c r="E1" t="e"><f>1/0</f><v>#DIV/0!</v></c>',
  F1: '<c r="F1" t="b"><f>1=2</f><v>0</v></c>',
  G1: '<c r="G1" t="str"><f>"a"&amp;"b"</f><v>ab</v></c>',
  B2: '<c r="B2"><f t="shared" si="0"/><v>8</v></c>',
  C2: '<c r="C2"><v>8</v></c>',
  B3: '<c r="B3"><f t="shared" si="0"/><v>10</v></c>',
};
const expected = {
  A1: { formula: '1+2', result: 3, text: 3 },
  B1: { formula: 'A1*2', shareType: 'shared', ref: 'B1:B3', result: 6, text: 6 },
  C1: { formula: 'B1:B2', shareType: 'array', ref: 'C1:C2', result: 6, text: 6 },
  D1: { formula: '1+1', text: '' },
  E1: { formula: '1/0', result: { error: '#DIV/0!' }, text: { error: '#DIV/0!' } },
  F1: { formula: '1=2', result: false, text: false },
  G1: { formula: '"a"&"b"', result: 'ab', text: 'ab' },
  B2: { sharedFormula: 'B1', result: 8, text: 8 },
};
const linked = Object.keys(expected);

async function source() {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  for (const address of linked) sheet.getCell(address).value = { text: address, ...link };
  for (const address of ['C2', 'B3']) sheet.getCell(address).value = address;
  const files = unzipSync(await book.xlsx.writeBuffer());
  let xml = strFromU8(files[path]);
  for (const [address, cell] of Object.entries(cells))
    xml = xml.replace(new RegExp(`<c r="${address}".*?</c>`), () => cell);
  files[path] = strToU8(xml);
  return zipSync(files);
}
function check(sheet) {
  for (const [address, value] of Object.entries(expected)) {
    const cell = sheet.getCell(address);
    assert.deepEqual(cell.value, { ...value, ...link }, address);
    assert.equal(cell.type, ValueType.Hyperlink, address);
    assert.deepEqual(cell.result, value.result, address);
    assert.equal(
      cell.formulaType,
      value.sharedFormula ? FormulaType.Shared : FormulaType.Master,
      address,
    );
  }
  assert.equal(sheet.getCell('B2').formula, 'A2*2');
  assert.deepEqual(sheet.getCell('B3').value, { sharedFormula: 'B1', result: 10 });
}
const load = async (bytes, options) => new Workbook().xlsx.load(bytes, options);
const sheetXml = (bytes) => strFromU8(unzipSync(bytes)[path]);

test('a formula with a link keeps its expression, result and derived label', () => {
  const sheet = new Workbook().addWorksheet();
  const cell = sheet.getCell('A1');
  cell.value = { formula: 'SUM(B1:B2)', result: 3, ...link };
  assert.deepEqual(cell.value, { formula: 'SUM(B1:B2)', result: 3, text: 3, ...link });
  assert.equal(cell.type, ValueType.Hyperlink);
  assert.equal(cell.effectiveType, ValueType.Hyperlink);
  assert.equal(cell.isHyperlink, true);
  assert.equal(cell.hyperlink, link.hyperlink);
  assert.equal(cell.text, '3');
  assert.equal(cell.toCsvString(), link.hyperlink);
  assert.equal(cell.formula, 'SUM(B1:B2)');
  assert.equal(cell.result, 3);
  assert.equal(cell.formulaType, FormulaType.Master);
  assert.deepEqual(cell.model, {
    address: 'A1',
    type: ValueType.Hyperlink,
    style: {},
    formula: 'SUM(B1:B2)',
    result: 3,
    text: 3,
    ...link,
  });

  const copy = sheet.getCell('A2');
  copy.value = cell.value;
  assert.deepEqual(copy.value, cell.value);
  copy.value = { sharedFormula: 'A1', hyperlink: link.hyperlink };
  assert.deepEqual(copy.value, {
    sharedFormula: 'A1',
    text: '',
    hyperlink: link.hyperlink,
  });
  assert.equal(copy.formula, 'SUM(B2:B3)');
  assert.equal(copy.formulaType, FormulaType.Shared);

  copy.value = { formula: '1', result: null, ...link };
  assert.deepEqual(copy.value, { formula: '1', text: '', ...link });
  assert.equal(copy.result, null);
  copy.value = { formula: '1', result: 1, hyperlink: undefined };
  assert.deepEqual(copy.value, { formula: '1', result: 1 });
  assert.equal(copy.type, ValueType.Formula);
  copy.value = { text: 'Plain', ...link };
  assert.equal(copy.formula, undefined);
  assert.equal(copy.formulaType, undefined);

  // A merged follower reads the expression and link of its master.
  sheet.mergeCells('A1:B1');
  assert.equal(sheet.getCell('B1').formula, 'SUM(B1:B2)');
  assert.equal(sheet.getCell('B1').hyperlink, link.hyperlink);
  assert.equal(sheet.getCell('B1').formulaType, undefined);
});

test('a second label and invalid links are rejected without replacing the cell', () => {
  const cell = new Workbook().addWorksheet().getCell('A1');
  const value = { formula: '1+2', result: 3, ...link };
  cell.value = value;
  for (const change of [
    { text: 'Total' },
    { text: '3' },
    { text: null },
    { text: '', result: 0 },
    { text: { richText: [{ text: '3' }] } },
    { text: day, result: new Date(day.getTime() + 1000) },
    { text: { error: '#N/A' }, result: { error: '#REF!' } },
  ]) {
    assert.throws(() => (cell.value = { ...value, ...change }), {
      name: 'TypeError',
      message: 'The label of a linked formula must match its result',
    });
    assert.throws(() => (cell.model = { ...cell.model, ...change }), TypeError);
  }
  // Only a model without a result may state it as text, as ExcelJS models do.
  assert.throws(() => (cell.value = { formula: '1+2', text: 'Total', ...link }), TypeError);
  for (const change of [
    { hyperlink: '' },
    { hyperlink: 'bad\u0001' },
    { tooltip: 3 },
    { result: { richText: [{ text: 'x' }] } },
    { error: '#N/A' },
    { formula: '' },
  ])
    assert.throws(() => (cell.value = { ...value, ...change }));
  assert.deepEqual(cell.value, { ...value, text: 3 });
  // Equal dates and errors need not be the same object.
  for (const make of [() => new Date(day), () => ({ error: '#N/A' })]) {
    cell.value = { ...value, result: make(), text: make() };
    assert.deepEqual(cell.value, { ...value, result: make(), text: make() });
  }
});

test('the label follows edits of a live date or error result', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const [date, error] = [sheet.getCell('A1'), sheet.getCell('A2')];
  date.value = { formula: 'TODAY()', result: new Date(day), ...link };
  date.numFmt = 'yyyy-mm-dd';
  error.value = { formula: 'NA()', result: { error: '#N/A' }, ...link };
  assert.equal(date.value.text, date.result);
  assert.equal(error.value.text, error.result);
  date.value.text.setUTCDate(1);
  error.result.error = '#REF!';
  const first = new Date(Date.UTC(2024, 1, 1));
  // A CSV callback gets its own date for both fields.
  await book.csv.writeBuffer({
    map(value) {
      if (value.error || value.formula !== 'TODAY()') return '';
      assert.equal(value.text, value.result);
      assert.notEqual(value.result, date.result);
      value.text.setUTCDate(9);
      return '';
    },
  });
  const { model } = book;
  const [a, b] = model.worksheets[0].rows.map((row) => row.cells[0]);
  assert.equal(a.text, a.result);
  assert.equal(b.text, b.result);
  const copy = new Workbook();
  copy.model = model;
  for (const next of [book, copy, await load(await book.xlsx.writeBuffer())]) {
    const values = next.getWorksheet();
    assert.deepEqual(values.getCell('A1').value, {
      formula: 'TODAY()',
      result: first,
      text: first,
      ...link,
    });
    assert.deepEqual(values.getCell('A2').result, { error: '#REF!' });
    assert.equal(values.getCell('A2').text, '#REF!');
    // Relocation reassigns the live value.
    values.spliceRows(1, 0, []);
    assert.deepEqual(values.getCell('A2').value.text, first);
    assert.equal(values.getCell('A2').value.text, values.getCell('A2').result);
  }
});

test('ordinary, shared and array formulas keep their links through files and models', async () => {
  const bytes = await source();
  const book = await load(bytes, { limits: { maxCells: Object.keys(cells).length, maxRows: 3 } });
  check(book.getWorksheet());
  const copy = new Workbook();
  copy.model = book.model;
  check(copy.getWorksheet());
  const direct = new Workbook().addWorksheet('Data');
  direct.model = book.getWorksheet().model;
  check(direct);
  for (const next of [book, copy]) {
    for (const useSharedStrings of [true, false]) {
      const saved = await next.xlsx.writeBuffer({ useSharedStrings });
      const xml = sheetXml(saved);
      for (const [address, cell] of Object.entries(cells))
        assert.ok(xml.includes(cell), `${address} in ${xml}`);
      assert.equal(xml.match(/<hyperlink /g).length, linked.length);
      check((await load(saved)).getWorksheet());
    }
  }
  const plain = (await load(bytes, { ignoreNodes: ['hyperlinks'] })).getWorksheet();
  assert.equal(plain.getCell('A1').type, ValueType.Formula);
  assert.deepEqual(plain.getCell('A1').value, { formula: '1+2', result: 3 });
});

test('a relationship to a missing cell allocates nothing beside a linked formula', async () => {
  const files = unzipSync(await source());
  files[path] = strToU8(strFromU8(files[path]).replace('ref="A1"', 'ref="A9"'));
  const sheet = (await load(zipSync(files))).getWorksheet();
  assert.equal(sheet.findRow(9), undefined);
  assert.deepEqual(sheet.getCell('A1').value, { formula: '1+2', result: 3 });
});

test('models read by ExcelJS restore the expression beside the link', () => {
  // ExcelJS moves the result to text and leaves the other keys undefined.
  const records = {
    A1: { formula: '1+2', result: undefined, text: 3 },
    B1: { formula: 'A1*2', shareType: 'shared', ref: 'B1:B3', result: undefined, text: 6 },
    C1: { formula: 'B1:B2', shareType: 'array', ref: 'C1:C2', result: undefined, text: 6 },
    D1: { formula: '1+1', result: undefined, text: undefined },
    E1: { formula: '1/0', text: { error: '#DIV/0!' } },
    F1: { formula: '1=2', text: false },
    G1: { formula: '"a"&"b"', text: 'ab', ssId: 4 },
    B2: { sharedFormula: 'B1', text: 8 },
  };
  const sheet = new Workbook().addWorksheet();
  for (const [address, record] of Object.entries(records))
    sheet.getCell(address).model = {
      address,
      type: ValueType.Hyperlink,
      style: {},
      value: undefined,
      ...record,
      ...link,
    };
  sheet.getCell('B3').value = { sharedFormula: 'B1', result: 10 };
  check(sheet);
  const cell = sheet.getCell('A1');
  const { hyperlink, ...incomplete } = cell.model;
  assert.throws(() => (cell.model = incomplete), /Incomplete hyperlink model/);
  assert.throws(() => (cell.model = { ...cell.model, sharedFormula: 'B1', ref: 'A1' }), TypeError);
});

test('linked formula groups move, duplicate and come apart with their links', async () => {
  const bytes = await source();
  const shift = (value) => ({
    ...value,
    ...(value.ref && { ref: value.ref.replace(/\d/g, (n) => Number(n) + 1) }),
    ...(value.sharedFormula && { sharedFormula: 'B2' }),
    ...link,
  });
  const rows = (await load(bytes)).getWorksheet();
  rows.spliceRows(1, 0, ['Head']);
  for (const [address, value] of Object.entries(expected)) {
    const target = address[0] + (Number(address[1]) + 1);
    assert.deepEqual(rows.getCell(target).value, shift(value), target);
  }
  assert.equal(rows.getCell('B3').formula, 'A2*2');

  const columns = (await load(bytes)).getWorksheet();
  columns.spliceColumns(1, 0, []);
  assert.deepEqual(columns.getCell('B1').value, { ...expected.A1, ...link });
  assert.deepEqual(columns.getCell('C1').value, { ...expected.B1, ref: 'C1:C3', ...link });
  assert.deepEqual(columns.getCell('C2').value, {
    sharedFormula: 'C1',
    result: 8,
    text: 8,
    ...link,
  });

  const held = (await load(bytes)).getWorksheet();
  assert.throws(() => held.spliceRows(1, 1), /part of the array formula group C1:C2/);
  assert.throws(() => held.duplicateRow(1), /part of the array formula group C1:C2/);
  check(held);
  // Removing the first row of a group leaves an ordinary formula with its link.
  held.getCell('C1').value = null;
  held.getCell('A5').value = 'kept';
  held.spliceRows(1, 1);
  assert.deepEqual(held.getCell('B1').value, { formula: 'A1*2', result: 8, text: 8, ...link });
  assert.deepEqual(held.getCell('B2').value, { formula: 'A2*2', result: 10 });
  held.insertRow(1, []);
  held.getCell('B2').value = { ...expected.B2, ...link };
  held.getCell('B3').value = null;
  held.getCell('B1').value = { formula: 'A1*2', ...link };
  held.duplicateRow(2, 2);
  for (const row of [3, 4]) {
    assert.deepEqual(held.getCell(row, 2).value, { ...expected.B2, ...link });
    assert.equal(held.getCell(row, 2).formula, `A${row}*2`);
  }

  const single = new Workbook().addWorksheet();
  single.getCell('A1').value = {
    formula: '1+1',
    shareType: 'shared',
    ref: 'A1:B1',
    result: 2,
    ...link,
  };
  single.getCell('B1').value = { sharedFormula: 'A1', result: 2, ...link };
  single.duplicateRow(1, 1, true);
  assert.deepEqual(single.getCell('A2').value, {
    formula: '1+1',
    shareType: 'shared',
    ref: 'A2:B2',
    result: 2,
    text: 2,
    ...link,
  });
  assert.deepEqual(single.getCell('B2').value, {
    sharedFormula: 'A2',
    result: 2,
    text: 2,
    ...link,
  });
});

test('both writers keep linked formulas and CSV shows their targets', async () => {
  const names = Object.keys(cells);
  const values = (await load(await source())).getWorksheet();
  for (const useSharedStrings of [true, false]) {
    const writer = new stream.xlsx.WorkbookWriter({ useSharedStrings });
    const sheet = writer.addWorksheet('Data');
    for (const address of names) sheet.getCell(address).value = values.getCell(address).value;
    for (let row = 1; row <= 3; row++) sheet.getRow(row).commit();
    sheet.commit();
    await writer.commit();
    const bytes = writer.stream.read();
    const xml = sheetXml(bytes);
    for (const cell of Object.values(cells)) assert.ok(xml.includes(cell), cell);
    check((await load(bytes)).getWorksheet());
  }
  const csv = new TextDecoder().decode(await values.workbook.csv.writeBuffer());
  const url = link.hyperlink;
  assert.equal(csv, [Array(7).fill(url).join(','), `,${url},8`, ',10'].join('\n'));
});

test('an undeclared group with a linked master is written with inferred bounds', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.getCell('B1').value = { formula: 'A1*2', result: 2, ...link };
  sheet.getCell('B2').value = { sharedFormula: 'B1', result: 4 };
  sheet.getCell('B3').value = { sharedFormula: 'B1', result: 6, ...link };
  const bytes = await book.xlsx.writeBuffer();
  assert.match(sheetXml(bytes), /<f t="shared" ref="B1:B3" si="0">A1\*2<\/f>/);
  const copy = (await load(bytes)).getWorksheet();
  assert.equal(copy.getCell('B1').hyperlink, link.hyperlink);
  assert.deepEqual(copy.getCell('B2').value, { sharedFormula: 'B1', result: 4 });
  assert.deepEqual(copy.getCell('B3').value, { sharedFormula: 'B1', result: 6, text: 6, ...link });
});
