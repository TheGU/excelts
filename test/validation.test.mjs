import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook, stream } from '@thegu/excelts';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

test('custom and list validations retain shared boolean arrays until XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const formulae = [false];
  const custom = { type: 'custom', formulae };
  sheet.getCell('A1').dataValidation = custom;
  sheet.getCell('A2').dataValidation = custom;
  sheet.getCell('B1').dataValidation = { type: 'list', formulae };
  const copy = new Workbook();
  copy.model = book.model;
  const tab = copy.getWorksheet();
  const copied = tab.getCell('A1').dataValidation;
  assert.notEqual(copied.formulae, formulae);
  assert.equal(copied, tab.getCell('A2').dataValidation);
  assert.equal(copied.formulae, tab.getCell('B1').dataValidation.formulae);
  formulae[0] = true;
  assert.deepEqual(copied.formulae, [false]);
  for (const [source, expected] of [
    [copy, 'false'],
    [book, 'true'],
  ]) {
    const bytes = await source.xlsx.writeBuffer();
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.ok(xml.includes('sqref="A1:A2"'));
    assert.equal(xml.split('<formula1>' + expected + '</formula1>').length - 1, 2);
    const loaded = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    for (const address of ['A1', 'A2', 'B1'])
      assert.deepEqual(loaded.getCell(address).dataValidation.formulae, [expected]);
  }
});

test('a cached custom formula cannot make a boolean into a numeric validation bound', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  const formulae = [true];
  const rule = { type: 'custom', formulae };
  cell.dataValidation = rule;
  for (const type of ['whole', 'decimal', 'textLength', 'date', 'time']) {
    assert.throws(() => {
      cell.dataValidation = { type, operator: 'equal', formulae };
    }, TypeError);
    assert.equal(cell.dataValidation, rule);
  }
  formulae[0] = 1;
  sheet.getCell('B1').dataValidation = { type: 'whole', operator: 'equal', formulae };
  formulae[0] = false;
  assert.throws(() => book.model, TypeError);
  await assert.rejects(book.xlsx.writeBuffer(), TypeError);
  formulae[0] = 1;
  const invalid = book.model;
  invalid.worksheets[0].dataValidations.A1.formulae[0] = false;
  assert.throws(() => {
    book.model = invalid;
  }, TypeError);
  assert.equal(book.getWorksheet(), sheet);
  await book.xlsx.writeBuffer();
});

test('a model transfer preserves omitted operators until the first XLSX reload', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const types = ['whole', 'decimal', 'date', 'textLength', 'time'];
  for (const [i, type] of types.entries()) {
    const formulae = type === 'date' ? [new Date('2025-01-01Z'), new Date('2025-12-31Z')] : [0, 1];
    sheet.getCell(i + 1, 1).dataValidation = { type, formulae };
  }
  const copy = new Workbook();
  copy.model = book.model;
  const reloaded = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
  for (const i of types.keys()) {
    const rule = copy.getWorksheet().getCell(i + 1, 1).dataValidation;
    assert.equal(Object.hasOwn(rule, 'operator'), false);
    assert.equal(reloaded.getWorksheet().getCell(i + 1, 1).dataValidation.operator, 'between');
  }
});

test('time limits keep fractional text and shared edits in either calendar', async () => {
  for (const date1904 of [false, true]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    const limits = [0, '0.7500'];
    sheet.dataValidations.add('A1:A1048576', { type: 'time', formulae: limits });
    const rule = {
      type: 'time',
      operator: 'notBetween',
      formulae: ['$A$1', 'IF(B1<1,TIME(10,0,0),0)'],
    };
    sheet.getCell('B2').dataValidation = rule;
    const bytes = await book.xlsx.writeBuffer();
    assert.deepEqual(limits, [0, '0.7500']);
    const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
    assert.match(
      xml,
      /<dataValidation type="time" sqref="A1:A1048576"><formula1>0<\/formula1><formula2>0\.7500<\/formula2>/,
    );
    const copy = await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } });
    const result = copy.getWorksheet();
    assert.equal(result.findRow(1000), undefined);
    const shared = result.dataValidations.find('A1000');
    assert.deepEqual(shared, { type: 'time', operator: 'between', formulae: ['0', '0.7500'] });
    assert.deepEqual(result.getCell('B2').dataValidation, rule);
    shared.formulae[1] = 'TIME(17,0,0)';
    assert.equal(result.dataValidations.find('A1048576'), shared);
    const again = await new Workbook().xlsx.load(await copy.xlsx.writeBuffer());
    assert.deepEqual(again.getWorksheet().dataValidations.find('A1'), shared);
  }
});

test('importing time validation preserves numeric text and skips malformed rules', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A1').dataValidation = { type: 'decimal', formulae: [0.25, 0.75] };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(parts[path]).replace('type="decimal"', 'type="time"');
  const load = (text) => book.xlsx.load(zipSync({ ...parts, [path]: strToU8(text) }));
  await load(xml);
  const loaded = book.getWorksheet();
  assert.deepEqual(loaded.getCell('A1').dataValidation.formulae, ['0.25', '0.75']);
  await load(xml.replace('<formula2>0.75</formula2>', ''));
  assert.deepEqual(book.getWorksheet().getCell('A1').dataValidation.formulae, ['0.25']);
  await load(xml.replace('type="time"', 'type="time" operator="unknown"'));
  assert.equal(book.getWorksheet().getCell('A1').dataValidation, undefined);
});

test('time validation checks formula counts and types on replacement and live edits', async () => {
  const book = new Workbook();
  const cell = book.addWorksheet().getCell('A1');
  const rule = { type: 'time', operator: 'equal', formulae: [0.5] };
  cell.dataValidation = rule;
  for (const invalid of [
    { ...rule, formulae: [0.25, 0.5, 0.75] },
    { ...rule, formulae: [new Date(0)] },
    { ...rule, formulae: [NaN] },
    { ...rule, formulae: [''] },
  ]) {
    assert.throws(() => {
      cell.dataValidation = invalid;
    });
    assert.equal(cell.dataValidation, rule);
  }
  rule.formulae.push(0.75, 1);
  await assert.rejects(book.xlsx.writeBuffer(), /validation formula count/);
  rule.formulae.splice(1);
  await book.xlsx.writeBuffer();
});

const list = {
  type: 'list',
  formulae: ['"Yes,No"'],
  allowBlank: true,
  showErrorMessage: true,
  errorStyle: 'stop',
  errorTitle: 'Choose',
  error: 'Yes & No',
  showInputMessage: true,
  promptTitle: 'Help',
  prompt: 'Select <one>',
};
test('rules on blank cells round-trip with prompts, formulae, dates and both date systems', async () => {
  for (const date1904 of [true, false]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    const rules = [
      list,
      { type: 'custom', formulae: ['LEN(B1)>0'] },
      { type: 'whole', operator: 'between', formulae: [1, 5] },
      { type: 'decimal', operator: 'greaterThan', formulae: [1.25] },
      { type: 'date', operator: 'lessThan', formulae: [new Date('2024-05-01Z')] },
      { type: 'textLength', operator: 'lessThanOrEqual', formulae: [40] },
    ];
    rules.forEach((rule, i) => {
      sheet.getCell(1, i + 1).dataValidation = rule;
    });
    const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
    assert.equal(copy.actualRowCount, 0);
    rules.forEach((rule, i) => assert.deepEqual(copy.getCell(1, i + 1).dataValidation, rule));
  }
});

test('ISO text in a date rule is written as a serial, unlike a formula or reference', async () => {
  // A rule copied through JSON holds text where it had dates.
  for (const [text, serials] of [
    ['2020-01-01', ['43831', '42369']],
    ['2020-01-01T00:00:00.000Z', ['43831', '42369']],
    ['2020-01-01T12:00', ['43831.5', '42369.5']],
    ['2020-01-01T06:00:00+06:00', ['43831', '42369']],
    ['2020-02-31', ['2020-02-31', '2020-02-31']],
    ['TODAY()', ['TODAY()', 'TODAY()']],
    ['$B$1', ['$B$1', '$B$1']],
    ['43831', ['43831', '43831']],
  ])
    for (const [i, date1904] of [false, true].entries()) {
      const book = new Workbook();
      book.properties.date1904 = date1904;
      const sheet = book.addWorksheet();
      const rule = { type: 'date', operator: 'greaterThan', formulae: [text] };
      sheet.getCell('A1').dataValidation = rule;
      sheet.getCell('A2').dataValidation = { ...rule, type: 'custom' };
      const xml = strFromU8(unzipSync(await book.xlsx.writeBuffer())['xl/worksheets/sheet1.xml']);
      assert.deepEqual(
        Array.from(xml.matchAll(/<formula1>(.*?)<\/formula1>/g), ([, value]) => value),
        [serials[i], text],
      );
      assert.deepEqual(sheet.getCell('A1').dataValidation.formulae, [text]);
    }
});

test('range validation stays sparse and supports exceptions without overwriting neighbors', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.dataValidations.add('A1:C1048576', list);
  sheet.getCell('B3').dataValidation = { type: 'custom', formulae: ['B3<5'] };
  sheet.getCell('B4').dataValidation = undefined;
  assert.equal(sheet.findRow(1000), undefined);
  const bytes = await book.xlsx.writeBuffer();
  const copy = (await new Workbook().xlsx.load(bytes, { limits: { maxCells: 1 } })).getWorksheet();
  // Accessing B3 and B4 created blank handles. Their rows survive the
  // first save, but the range itself never allocates cells or fills gaps.
  assert.equal(copy.rowCount, 4);
  assert.equal(copy.actualRowCount, 0);
  assert.deepEqual(
    copy.allocatedRows().map((row) => [row.number, row.cellCount]),
    [
      [3, 0],
      [4, 0],
    ],
  );
  assert.equal(copy.findRow(1000), undefined);
  assert.deepEqual(copy.getCell('A3').dataValidation, list);
  assert.equal(copy.getCell('B3').dataValidation.type, 'custom');
  assert.equal(copy.getCell('B4').dataValidation, undefined);
  assert.deepEqual(copy.getCell('C1048576').dataValidation, list);
  await assert.rejects(book.xlsx.load(bytes, { limits: { maxValidationRanges: 1 } }), {
    code: 'LIMIT',
    limit: 'maxValidationRanges',
  });
  assert.equal(book.getWorksheet(), sheet);
});

test('invalid rule replacement preserves the live date and model snapshots isolate it', () => {
  const cell = new Workbook().addWorksheet().getCell('C3');
  const date = new Date('2024-01-01Z');
  cell.dataValidation = { type: 'date', operator: 'equal', formulae: [date] };
  const captured = cell.worksheet.model.dataValidations.C3;
  date.setUTCFullYear(2025);
  assert.equal(cell.dataValidation.formulae[0], date);
  assert.equal(captured.formulae[0].getUTCFullYear(), 2024);
  captured.formulae[0].setTime(0);
  for (const rule of [
    { type: 'other', formulae: ['1'] },
    { type: 'whole', operator: 'between', formulae: [1, 2, 3] },
    { type: 'date', operator: 'equal', formulae: [new Date(NaN)] },
    { type: 'list', formulae: [''] },
  ]) {
    assert.throws(() => {
      cell.dataValidation = rule;
    });
  }
  assert.equal(cell.dataValidation.formulae[0].getUTCFullYear(), 2025);
});

test('the README error alert exports as stop without changing the assigned rule', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Alerts');
  const styles = ['error', 'stop', 'warning', 'information', undefined];
  const rules = styles.map((errorStyle) => ({
    type: 'whole',
    operator: 'notEqual',
    showErrorMessage: true,
    formulae: [5],
    errorTitle: 'Five',
    error: 'The value must not be Five',
    ...(errorStyle && { errorStyle }),
  }));
  rules.forEach((rule, i) => {
    sheet.getCell(1, i + 1).dataValidation = rule;
  });
  const bytes = await book.xlsx.writeBuffer();
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  assert.equal(xml.split('errorStyle="stop"').length - 1, 2);
  assert.ok(!xml.includes('errorStyle="error"'));
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  rules.forEach((rule, i) => {
    assert.deepEqual(sheet.getCell(1, i + 1).dataValidation, rule);
    assert.deepEqual(
      copy.getCell(1, i + 1).dataValidation,
      rule.errorStyle === 'error' ? { ...rule, errorStyle: 'stop' } : rule,
    );
  });
});

test('shared validation edits survive both saves while model snapshots detach', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  const rule = { type: 'whole', operator: 'between', formulae: [1, 5], prompt: 'Original' };
  const cell = sheet.getCell('A1');
  cell.dataValidation = rule;
  assert.equal(sheet.dataValidations.add('C2', rule), rule);
  assert.equal(sheet.dataValidations.find('A1'), rule);
  assert.equal(sheet.dataValidations.model.A1, rule);
  assert.equal(cell.dataValidation, rule);
  const snapshot = sheet.model;
  cell.dataValidation.formulae[1] = 9;
  sheet.dataValidations.model.C2.prompt = 'Edited';
  assert.deepEqual(snapshot.dataValidations.A1.formulae, [1, 5]);
  assert.equal(snapshot.dataValidations.C2.prompt, 'Original');
  const saved = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  const imported = saved.getWorksheet().getCell('A1');
  assert.deepEqual(imported.dataValidation, rule);
  assert.deepEqual(saved.getWorksheet().getCell('C2').dataValidation, rule);
  imported.dataValidation.formulae[0] = 3;
  const copy = await new Workbook().xlsx.load(await saved.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().getCell('A1').dataValidation.formulae, [3, 9]);
});

test('invalid live validation edits block capture and export until repaired', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Edit');
  const rule = { type: 'whole', operator: 'between', formulae: [1, 5] };
  sheet.getCell('C3').dataValidation = rule;
  rule.formulae.push(6);
  assert.throws(() => sheet.model, /formula count/);
  await assert.rejects(book.xlsx.writeBuffer(), /formula count/);
  rule.formulae.pop();
  rule.showInputMessage = 'yes';
  assert.throws(() => book.model, /validation flag/);
  rule.showInputMessage = true;
  const result = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.deepEqual(result.getWorksheet().getCell('C3').dataValidation, rule);
});

test('editing a range rule stays sparse after a cell replacement', () => {
  const sheet = new Workbook().addWorksheet();
  const rule = { ...list, formulae: [...list.formulae] };
  sheet.dataValidations.add('A1:C1048576', rule);
  sheet.getCell('B3').dataValidation = { type: 'custom', formulae: ['B3<5'] };
  sheet.getCell('A1').dataValidation.prompt = 'Updated';
  assert.equal(sheet.dataValidations.find('C1048576').prompt, 'Updated');
  assert.equal(sheet.dataValidations.find('B3').prompt, undefined);
  assert.equal(sheet.findRow(1048576), undefined);
});

test('a frozen input produces an editable validation without changing the template', () => {
  const template = Object.freeze({
    type: 'whole',
    operator: 'between',
    formulae: Object.freeze([1, 5]),
  });
  const sheet = new Workbook().addWorksheet();
  const rule = sheet.dataValidations.add('A1', template);
  rule.formulae[1] = 10;
  rule.prompt = 'New value';
  assert.deepEqual(sheet.getCell('A1').dataValidation.formulae, [1, 10]);
  assert.deepEqual(template.formulae, [1, 5]);
  assert.equal(template.prompt, undefined);
});

test('streaming commit validates live edits and captures dates once', async () => {
  const writer = new stream.xlsx.WorkbookWriter();
  const sheet = writer.addWorksheet('Dates');
  const cutoff = new Date('2024-01-01Z');
  sheet.getCell('B2').dataValidation = { type: 'date', operator: 'lessThan', formulae: [cutoff] };
  cutoff.setUTCFullYear(2025);
  sheet.commit();
  cutoff.setUTCFullYear(2026);
  await writer.commit();
  const copy = await new Workbook().xlsx.load(writer.stream.read());
  assert.equal(copy.getWorksheet().getCell('B2').dataValidation.formulae[0].getUTCFullYear(), 2025);
  const invalid = new stream.xlsx.WorkbookWriter();
  const badSheet = invalid.addWorksheet('Invalid');
  const rule = badSheet.dataValidations.add('A1', { type: 'list', formulae: ['"a,b"'] });
  rule.formulae.push('1', '2');
  assert.throws(() => badSheet.commit(), /formula count/);
  assert.equal(badSheet.committed, false);
  await assert.rejects(invalid.commit(), /formula count/);
});

function exportedRanges(bytes) {
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']);
  const refs = Array.from(
    xml.matchAll(/<dataValidation [^>]*sqref="([^"]+)"/g),
    (match) => match[1],
  );
  assert.ok(xml.includes(`<dataValidations count="${refs.length}">`));
  return refs.sort();
}

test('validation rectangles grow down then right and stay linked across saves in both writers', async () => {
  for (const streaming of [false, true]) {
    const book = streaming ? new stream.xlsx.WorkbookWriter() : new Workbook();
    const sheet = book.addWorksheet('Rules');
    const rule = { type: 'whole', operator: 'between', formulae: [1, 10], allowBlank: true };
    const keys = ['B2', 'C1', 'B1', 'A2', 'C4', 'A1'];
    for (const address of keys) sheet.dataValidations.add(address, structuredClone(rule));
    let bytes;
    if (streaming) {
      sheet.commit();
      await book.commit();
      bytes = book.stream.read();
    } else bytes = await book.xlsx.writeBuffer();
    assert.deepEqual(exportedRanges(bytes), ['A1:B2', 'C1', 'C4']);
    assert.deepEqual(Object.keys(sheet.dataValidations.model), keys);
    assert.notEqual(sheet.dataValidations.find('A1'), sheet.dataValidations.find('B2'));
    const copy = await new Workbook().xlsx.load(bytes, { limits: { maxValidationRanges: 3 } });
    copy.getWorksheet().getCell('A1').dataValidation.formulae[1] = 20;
    const saved = await copy.xlsx.writeBuffer();
    assert.deepEqual(exportedRanges(saved), ['A1:B2', 'C1', 'C4']);
    const final = await new Workbook().xlsx.load(saved);
    assert.deepEqual(
      keys.map((key) => final.getWorksheet().getCell(key).dataValidation.formulae[1]),
      [20, 10, 20, 20, 10, 20],
    );
  }
});

test('validation grouping compares dates by instant and keeps distinct thresholds in both calendars', async () => {
  for (const date1904 of [false, true]) {
    const book = new Workbook();
    book.properties.date1904 = date1904;
    const sheet = book.addWorksheet();
    const years = [2020, 2021, 2022, 2022];
    years.forEach((year, index) =>
      sheet.dataValidations.add('A' + (index + 1), {
        type: 'date',
        operator: 'equal',
        formulae: [new Date(Date.UTC(year, 0, 1))],
      }),
    );
    const bytes = await book.xlsx.writeBuffer();
    assert.deepEqual(exportedRanges(bytes), ['A1', 'A2', 'A3:A4']);
    const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
    assert.deepEqual(
      years.map((_, index) =>
        copy.getCell(index + 1, 1).dataValidation.formulae[0].getUTCFullYear(),
      ),
      years,
    );
  }
});

test('validation grouping respects gaps, individual options, removed records and existing ranges', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const map = sheet.dataValidations.model;
  map.A1 = list;
  map.A2 = { ...list, prompt: 'Different' };
  map.A3 = { ...list, showErrorMessage: false };
  map.A4 = { ...list, errorTitle: 'Different' };
  map.A5 = { ...list, formulae: ['"No,Yes"'] };
  map.A6 = undefined;
  map.A7 = undefined;
  map.A8 = { type: 'any', prompt: 'Optional' };
  map.A9 = { type: 'any', prompt: 'Optional' };
  map['C1:C1048576'] = list;
  map.D1 = list;
  map.D3 = list;
  map.E1 = list;
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(exportedRanges(bytes), [
    'A1',
    'A2',
    'A3',
    'A4',
    'A5',
    'A6',
    'A7',
    'A8:A9',
    'C1:C1048576',
    'D1:E1',
    'D3',
  ]);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.dataValidations.find('D2'), undefined);
  assert.equal(copy.findRow(1048576), undefined);
  assert.equal(copy.dataValidations.find('C1048576').prompt, list.prompt);
});

test('validation grouping crosses numeric address boundaries without wrapping or overlapping', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  for (const address of [
    'AA10',
    'Z9',
    'Z10',
    'AA9',
    'AB10',
    'XFD1048576',
    'XFC1048576',
    'XFD1048575',
    'XFC1048575',
    'B1',
    'A1048576',
  ])
    sheet.dataValidations.add(address, list);
  const bytes = await book.xlsx.writeBuffer();
  assert.deepEqual(exportedRanges(bytes), [
    'A1048576',
    'AB10',
    'B1',
    'XFC1048575:XFD1048576',
    'Z9:AA10',
  ]);
  const copy = (await new Workbook().xlsx.load(bytes)).getWorksheet();
  assert.equal(copy.dataValidations.find('Z9'), copy.dataValidations.find('AA10'));
  assert.notEqual(copy.dataValidations.find('AB10'), copy.dataValidations.find('AA10'));
  assert.equal(copy.rowCount, 0);
});

test('rules for single cells interact with larger areas in any order', () => {
  const list = (text) => ({ type: 'list', formulae: [`"${text}"`] });
  const sheet = new Workbook().addWorksheet();
  const expected = new Map();
  const put = (address, rule) => {
    if (address.includes(':')) sheet.dataValidations.add(address, rule);
    else sheet.getCell(address).dataValidation = rule;
    const [first, last = first] = address.split(':');
    for (let row = +first.slice(1); row <= +last.slice(1); row++)
      for (let col = first.charCodeAt(0); col <= last.charCodeAt(0); col++)
        expected.set(String.fromCharCode(col) + row, rule);
  };
  const check = () => {
    for (let row = 1; row <= 8; row++)
      for (const col of 'ABCDE') {
        const rule = sheet.getCell(col + row).dataValidation;
        assert.equal(rule, expected.get(col + row), col + row);
      }
  };
  put('B2', list('one'));
  put('A1:C4', list('area'));
  put('B2', list('again'));
  put('B3', undefined);
  put('C4:D6', list('crossing'));
  put('D8', list('single'));
  check();
  sheet.dataValidations.remove('A1:B8');
  for (let row = 1; row <= 8; row++) for (const col of 'AB') expected.set(col + row, undefined);
  put('A5', list('after'));
  put('A1:E8', list('all'));
  check();
  // Every cell now belongs to the last area.
  assert.deepEqual(Object.keys(sheet.dataValidations.model), ['A1:E8']);
  assert.throws(() => {
    sheet.dataValidations.model = { A1: list('x'), 'A1:B2': list('y') };
  }, /Overlapping/);
  assert.throws(() => {
    sheet.dataValidations.model = { 'A1:B2': list('y'), B2: list('x') };
  }, /Overlapping/);
});

test('an empty error style is unset and only alert styles can be assigned or read', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'list', formulae: ['"a"'] };
  for (const [i, errorStyle] of ['', 0, null].entries())
    sheet.getCell(`A${i + 1}`).dataValidation = { ...rule, errorStyle };
  for (const errorStyle of ['bogus', 'Stop', 5])
    assert.throws(
      () => (sheet.getCell('B1').dataValidation = { ...rule, errorStyle }),
      RangeError,
      String(errorStyle),
    );
  sheet.getCell('C1').dataValidation = { ...rule, errorStyle: 'warning', error: 'kept' };
  const parts = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const xml = strFromU8(parts[path]);
  assert.equal(xml.split('errorStyle=').length, 2);
  parts[path] = strToU8(xml.replace('errorStyle="warning"', 'errorStyle="bogus"'));
  const loaded = await new Workbook().xlsx.load(zipSync(parts));
  assert.deepEqual(loaded.worksheets[0].getCell('C1').dataValidation, { ...rule, error: 'kept' });
});

// Excel keeps rules that refer to another sheet in this block in some files.
const extension = (body) =>
  '<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" ' +
  'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
  '<x14:dataValidations xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
  body +
  '</x14:dataValidations></ext></extLst>';
const extended = (attrs, sqref, ...formulae) =>
  `<x14:dataValidation ${attrs}>` +
  formulae
    .map((text, i) => `<x14:formula${i + 1}><xm:f>${text}</xm:f></x14:formula${i + 1}>`)
    .join('') +
  `<xm:sqref>${sqref}</xm:sqref></x14:dataValidation>`;

test('validations in the extension block load and save as ordinary ones', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Entry');
  book.addWorksheet('Lists');
  sheet.getCell('A1').dataValidation = { type: 'list', formulae: ['"ordinary"'] };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  files[path] = strToU8(
    strFromU8(files[path]).replace(
      '</worksheet>',
      extension(
        extended(
          'type="list" allowBlank="1" showErrorMessage="1" errorTitle="No"',
          'A1:A3 C1',
          'Lists!$A$1:$A$3',
        ) + extended('type="whole"', 'B1', 'Lists!$B$1', 'Lists!$B$2'),
      ) + '</worksheet>',
    ),
  );
  const bytes = zipSync(files);
  const check = (tab) => {
    // The ordinary element wins for the cell that both blocks describe.
    assert.deepEqual(tab.getCell('A1').dataValidation.formulae, ['"ordinary"']);
    for (const address of ['A2', 'A3', 'C1'])
      assert.deepEqual(tab.getCell(address).dataValidation, {
        type: 'list',
        formulae: ['Lists!$A$1:$A$3'],
        allowBlank: true,
        showErrorMessage: true,
        errorTitle: 'No',
      });
    assert.deepEqual(tab.getCell('B1').dataValidation, {
      type: 'whole',
      operator: 'between',
      formulae: ['Lists!$B$1', 'Lists!$B$2'],
    });
  };
  const loaded = await new Workbook().xlsx.load(bytes);
  check(loaded.getWorksheet('Entry'));
  check((await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer())).getWorksheet('Entry'));
  for (const name of ['dataValidations', 'extLst']) {
    const skipped = await new Workbook().xlsx.load(bytes, { ignoreNodes: [name] });
    assert.equal(skipped.getWorksheet('Entry').getCell('B1').dataValidation, undefined);
  }
  await assert.rejects(new Workbook().xlsx.load(bytes, { limits: { maxValidationRanges: 3 } }), {
    limit: 'maxValidationRanges',
  });
});

const validationEntries = (bytes, index = 1) =>
  [
    ...strFromU8(unzipSync(bytes)[`xl/worksheets/sheet${index}.xml`]).matchAll(
      /<dataValidation [^>]*sqref="([^"]+)"[^>]*(?<!\/)>(.*?)<\/dataValidation>/g,
    ),
  ].map(([, sqref, body]) => [sqref, body.replaceAll('&quot;', '"')]);

test('neighbors merge only when each cell keeps its own references', async () => {
  for (const [formula, merged] of [
    ['A1>0', false],
    ['=A1>0', false],
    ['$A1>0', false],
    ['A$1>0', false],
    ['SUM(A:A)>0', false],
    ['COUNTA(1:1)>0', false],
    ['Sheet2!A1:A3', false],
    ["'O''Brien'!a1", false],
    ['$A$1>0', true],
    ['=$A$1>0', true],
    ['SUM($A:$A,$1:$1)>0', true],
    ['Lists!$A$1:$A$3', true],
    ['"A1,B2"', true],
    ['AllowedNames', true],
    ['LOG10(5)>0', true],
  ]) {
    const book = new Workbook();
    const sheet = book.addWorksheet();
    for (const address of ['B1', 'B2'])
      sheet.getCell(address).dataValidation = { type: 'custom', formulae: [formula] };
    const stored = `<formula1>${formula.replace(/^=/, '')}</formula1>`.replaceAll('>0', '&gt;0');
    assert.deepEqual(
      validationEntries(await book.xlsx.writeBuffer()).map(([sqref, body]) => [
        sqref,
        body.replaceAll('&apos;', "'"),
      ]),
      merged
        ? [['B1:B2', stored]]
        : [
            ['B1', stored],
            ['B2', stored],
          ],
      formula,
    );
    assert.equal(sheet.getCell('B1').dataValidation.formulae[0], formula);
  }
  const cell = new Workbook().addWorksheet().getCell('A1');
  assert.throws(() => (cell.dataValidation = { type: 'custom', formulae: ['='] }), /Empty/);
});

test('a leading equals sign is removed once from validation bounds', async () => {
  const book = new Workbook();
  book.addWorksheet().getCell('A1').dataValidation = {
    type: 'whole',
    operator: 'between',
    formulae: ['=$B$1', ' == 2'],
  };
  assert.deepEqual(validationEntries(await book.xlsx.writeBuffer()), [
    ['A1', '<formula1>$B$1</formula1><formula2>= 2</formula2>'],
  ]);
});

test('assigning texts beyond the limits of Excel throws and loaded files keep them', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const cell = sheet.getCell('A1');
  const list = (length) => ({ type: 'list', formulae: [`"${'x'.repeat(length - 2)},y"`] });
  // Doubled quotes are one character of the list.
  cell.dataValidation = { type: 'list', formulae: [`"${'""'.repeat(255)}"`] };
  cell.dataValidation = list(255);
  cell.dataValidation = { type: 'list', formulae: ['Lists!' + 'A'.repeat(300)] };
  cell.dataValidation = { type: 'custom', formulae: [`A1="${'x'.repeat(300)}"`] };
  assert.throws(() => (cell.dataValidation = list(256)), /255 characters.*range/);
  assert.throws(() => sheet.dataValidations.add('B1', list(256)), RangeError);
  assert.throws(() => (sheet.dataValidations.model.B1 = list(256)), RangeError);
  assert.throws(() => (sheet.dataValidations.model = { B1: list(256) }), RangeError);
  for (const [key, limit] of [
    ['promptTitle', 32],
    ['errorTitle', 32],
    ['prompt', 255],
    ['error', 255],
  ]) {
    cell.dataValidation = { type: 'any', [key]: 'x'.repeat(limit) };
    assert.throws(
      () => (cell.dataValidation = { type: 'any', [key]: 'x'.repeat(limit + 1) }),
      new RegExp(`${key}.*${limit}`),
    );
  }
  cell.dataValidation = { type: 'list', formulae: ['"a"'], prompt: 'short' };
  const files = unzipSync(await book.xlsx.writeBuffer());
  const path = 'xl/worksheets/sheet1.xml';
  const long = 'x'.repeat(300);
  files[path] = strToU8(
    strFromU8(files[path])
      .replace('prompt="short"', `prompt="${long}" promptTitle="${long}"`)
      .replace('&quot;a&quot;', `&quot;${long}&quot;`)
      .replace('<formula1>"a"', `<formula1>"${long}"`),
  );
  const loaded = await new Workbook().xlsx.load(zipSync(files));
  const saved = await new Workbook().xlsx.load(await loaded.xlsx.writeBuffer());
  const rule = saved.getWorksheet().getCell('A1').dataValidation;
  assert.deepEqual([rule.prompt, rule.formulae], [long, [`"${long}"`]]);
  const copy = new Workbook();
  copy.model = loaded.model;
  assert.equal(copy.getWorksheet().getCell('A1').dataValidation.prompt, long);
});

test('a rule keeps its meaning in each of its areas', async () => {
  const path = 'xl/worksheets/sheet1.xml';
  const load = async (sqref, formula) => {
    const book = new Workbook();
    book.addWorksheet('Data').addRow([1]);
    const files = unzipSync(await book.xlsx.writeBuffer());
    const rule = `<dataValidation type="custom" sqref="${sqref}"><formula1>${formula}</formula1></dataValidation>`;
    files[path] = strToU8(
      strFromU8(files[path]).replace(
        '</sheetData>',
        `</sheetData><dataValidations count="1">${rule}</dataValidations>`,
      ),
    );
    return new Workbook().xlsx.load(zipSync(files));
  };
  const formulas = async (book, index) =>
    Object.fromEntries(
      validationEntries(await book.xlsx.writeBuffer(), index).map(([sqref, body]) => [
        sqref,
        body.replace(/<.?formula1>/g, ''),
      ]),
    );
  // The order of the areas is that of the file, whichever cell counts.
  for (const sqref of ['B1 D5:D6', 'E8:E9 C3', 'E3 C9', 'B1 B2']) {
    const book = await load(sqref, 'A1=0');
    assert.deepEqual(await formulas(book), { [sqref]: 'A1=0' });
    const [first, second] = sqref.split(' ').map((area) => area.split(':')[0]);
    const sheet = book.getWorksheet();
    const rule = sheet.getCell(first).dataValidation;
    assert.equal(sheet.getCell(second).dataValidation, rule);
    rule.formulae[0] = 'A2=0';
    assert.deepEqual(await formulas(book), { [sqref]: 'A2=0' });
  }

  const book = await load('E8:E9 C3', 'A1=0');
  const sheet = book.getWorksheet();
  const other = book.addWorksheet('Copy');
  other.model = { ...sheet.model, name: 'Copy' };
  assert.equal(other.getCell('E8').dataValidation.formulae[0], 'C6=0');
  assert.equal(other.getCell('C3').dataValidation.formulae[0], 'A1=0');
  const third = book.addWorksheet('View');
  third.dataValidations.model = sheet.dataValidations.model;
  assert.deepEqual(await formulas(book, 3), { 'E8:E9': 'C6=0', C3: 'A1=0' });
  sheet.getCell('C3').dataValidation = undefined;
  assert.deepEqual(await formulas(book), { 'E8:E9': 'C6=0' });

  const split = new Workbook();
  const cells = split.addWorksheet();
  cells.dataValidations.add('B1:B5', { type: 'custom', formulae: ['A1=$C1'] });
  cells.getCell('B2').dataValidation = { type: 'custom', formulae: ['A9=0'] };
  cells.getCell('B4').dataValidation = undefined;
  assert.deepEqual(await formulas(split), {
    B1: 'A1=$C1',
    B2: 'A9=0',
    B3: 'A3=$C3',
    B5: 'A5=$C5',
  });
  const loaded = await new Workbook().xlsx.load(await split.xlsx.writeBuffer());
  assert.deepEqual(await formulas(loaded), await formulas(split));
});

test('a rule read from a cell of a range keeps its meaning in other cells', async () => {
  const saved = async (book, index = 1) =>
    [
      ...strFromU8(
        unzipSync(await book.xlsx.writeBuffer())[`xl/worksheets/sheet${index}.xml`],
      ).matchAll(/<dataValidation [^>]*sqref="([^"]+)"[^>]*(?<!\/)><formula1>(.*?)<\/formula1>/g),
    ].map(([, sqref, formula]) => [sqref, formula]);
  const source = () => {
    const book = new Workbook();
    const sheet = book.addWorksheet('Source');
    sheet.dataValidations.add('C1:C5', { type: 'custom', formulae: ['B1=$A$1'] });
    return { book, sheet, target: book.addWorksheet('Target') };
  };
  const cells = ['C1', 'C2', 'C3', 'C4', 'C5'];
  for (const copy of [(rule) => rule, (rule) => ({ ...rule }), Object.freeze]) {
    const { book, sheet, target } = source();
    for (const cell of cells)
      target.getCell(cell).dataValidation = copy(sheet.getCell(cell).dataValidation);
    assert.deepEqual(await saved(book, 2), [['C1:C5', 'B1=$A$1']]);
    // The text stays that of the range, as in ExcelJS.
    assert.equal(target.getCell('C3').dataValidation.formulae[0], 'B1=$A$1');
    target.getCell('E9').dataValidation = target.getCell('C3').dataValidation;
    assert.deepEqual(await saved(book, 2), [
      ['C1:C5', 'B1=$A$1'],
      ['E9', 'D9=$A$1'],
    ]);
  }

  const { book, sheet, target } = source();
  for (const cell of cells)
    sheet.getCell(cell).dataValidation = { ...sheet.getCell(cell).dataValidation, error: 'No' };
  assert.deepEqual(await saved(book), [['C1:C5', 'B1=$A$1']]);
  sheet.getCell('C2').dataValidation = undefined;
  target.dataValidations.model = { ...sheet.dataValidations.model };
  for (const index of [1, 2])
    assert.deepEqual((await saved(book, index)).toSorted(), [
      ['C1', 'B1=$A$1'],
      ['C3:C5', 'B3=$A$1'],
    ]);
  // A model transfer gives each entry its own text.
  const single = ['C1', 'C3', 'C4', 'C5'].map((cell) => [cell, `B${cell[1]}=$A$1`]);
  target.model = { ...target.model, dataValidations: sheet.dataValidations.model };
  assert.deepEqual((await saved(book, 2)).toSorted(), single);

  book.model = {
    ...book.model,
    worksheets: book.model.worksheets.map((model) => ({
      ...model,
      dataValidations: sheet.dataValidations.model,
    })),
  };
  assert.deepEqual((await saved(book, 2)).toSorted(), single);

  // One rule object for two ranges counts from the first cell of each.
  const shared = { type: 'custom', formulae: ['B1>0'] };
  const other = source();
  other.sheet.dataValidations.add('C1:C5', shared);
  other.sheet.dataValidations.add('E3:E5', shared);
  other.target.dataValidations.model = { ...other.sheet.dataValidations.model };
  assert.deepEqual(await saved(other.book, 2), [
    ['C1:C5', 'B1&gt;0'],
    ['E3:E5', 'B1&gt;0'],
  ]);

  // A new formula means what it says. A rule that was read from its only cell moves.
  other.target.dataValidations.model = {};
  other.target.getCell('C4').dataValidation = {
    ...other.sheet.getCell('C4').dataValidation,
    formulae: ['B1=1'],
  };
  other.target.getCell('H7').dataValidation = other.target.getCell('C4').dataValidation;
  assert.deepEqual(await saved(other.book, 2), [
    ['C4', 'B1=1'],
    ['H7', 'G4=1'],
  ]);
});

test('a read never changes what the own rule of a caller means', async () => {
  const saved = async (book, index = 1) =>
    Object.fromEntries(
      validationEntries(await book.xlsx.writeBuffer(), index).map(([sqref, body]) => [
        sqref,
        body.replace(/<.?formula1>/g, '').replace('&gt;', '>'),
      ]),
    );
  const cells = (column, first, last) =>
    Array.from({ length: last - first + 1 }, (_, i) => `${column}${first + i}`);
  const start = (formula, ...ranges) => {
    const book = new Workbook();
    const [sheet, target] = [book.addWorksheet('Source'), book.addWorksheet('Target')];
    const rule = { type: 'custom', formulae: [formula] };
    for (const range of ranges) sheet.dataValidations.add(range, rule);
    return { book, sheet, target, rule };
  };

  for (const read of [
    (sheet) => sheet.getCell('C12').dataValidation,
    (sheet) => sheet.getCell('C13').dataValidation.formulae[0],
    (sheet) => sheet.dataValidations.find('C12:C13'),
    (sheet) => ({ ...sheet.dataValidations.model }),
    (sheet) => JSON.stringify(sheet.dataValidations.model),
  ])
    for (const use of [
      (sheet, rule) => sheet.dataValidations.add('C2:C4', rule),
      (sheet, rule) => (sheet.dataValidations.model = { 'C2:C4': rule }),
      (sheet, rule) => (sheet.dataValidations.model['C2:C4'] = rule),
      (sheet, rule) => sheet.dataValidations.add('C2:C4', { ...rule }),
    ]) {
      const { book, sheet, target, rule } = start('$B2>0', 'C12:C14');
      read(sheet);
      use(target, rule);
      assert.deepEqual(await saved(book, 2), { 'C2:C4': '$B2>0' });
      assert.deepEqual(await saved(book), { 'C12:C14': '$B2>0' });
    }

  // Rules of one object keep the cell they were read from, whatever is read later.
  for (const between of [
    () => {},
    (sheet) => JSON.stringify(sheet.dataValidations.model),
    (sheet) => sheet.model,
  ])
    for (const copy of [(rule) => rule, (rule) => ({ ...rule })]) {
      const { book, sheet, target } = start('B1>0', 'C1:C3', 'E11:E13');
      const read = [...cells('C', 1, 3), ...cells('E', 11, 13)].map((cell) => [
        cell,
        copy(sheet.getCell(cell).dataValidation),
      ]);
      between(sheet);
      for (const [cell, rule] of read) target.getCell(cell).dataValidation = rule;
      assert.deepEqual(await saved(book, 2), { 'C1:C3': 'B1>0', 'E11:E13': 'B1>0' });
    }

  // A spread view does not depend on the order of its keys.
  const { book, sheet, target } = start('B1>0');
  sheet.getCell('F9').dataValidation = undefined;
  sheet.dataValidations.add('C1:C4', { type: 'custom', formulae: ['B1>0'] });
  sheet.getCell('F9').dataValidation = sheet.getCell('C2').dataValidation;
  target.dataValidations.model = { ...sheet.dataValidations.model };
  for (const index of [1, 2])
    assert.deepEqual(await saved(book, index), { F9: 'E9>0', 'C1:C4': 'B1>0' });
});

test('a rule read from one cell moves with it, and typed text stays', async () => {
  const saved = async (book) =>
    validationEntries(await book.xlsx.writeBuffer()).map(([sqref, body]) => [
      sqref,
      body.replace(/<.?formula1>/g, '').replace('&gt;', '>'),
    ]);
  const template = { type: 'custom', formulae: ['$B2>0'] };
  for (const loaded of [false, true])
    for (const copy of [(rule) => rule, (rule) => ({ ...rule })]) {
      let book = new Workbook();
      book.addWorksheet().getCell('C2').dataValidation = template;
      if (loaded) book = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
      const sheet = book.getWorksheet();
      for (const row of [3, 4, 7])
        sheet.getCell(`C${row}`).dataValidation = copy(sheet.getCell('C2').dataValidation);
      assert.deepEqual(await saved(book), [
        ['C2:C4', '$B2>0'],
        ['C7', '$B7>0'],
      ]);
    }
  const book = new Workbook();
  const sheet = book.addWorksheet();
  for (const cell of ['C2', 'C3']) sheet.getCell(cell).dataValidation = template;
  assert.deepEqual(await saved(book), [
    ['C2', '$B2>0'],
    ['C3', '$B2>0'],
  ]);
});

test('a rule that a caller reads stays linked to the assigned rule', async () => {
  const saved = async (book, index = 1) =>
    validationEntries(await book.xlsx.writeBuffer(), index).map(([sqref, body]) => [
      sqref,
      ...[...body.matchAll(/<formula[12]>(.*?)</g)].map(([, text]) => text.replace('&gt;', '>')),
    ]);
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const rule = { type: 'custom', formulae: ['B1>0'], prompt: 'Old' };
  assert.equal(sheet.dataValidations.add('C1:C4', rule), rule);
  const read = sheet.getCell('C2').dataValidation;
  assert.equal(sheet.getCell('C3').dataValidation, read);
  assert.deepEqual(read, rule);
  assert.deepEqual(JSON.parse(JSON.stringify(read)), rule);
  assert.ok(Array.isArray(read.formulae));
  // The one use of a plain object that a link cannot offer.
  assert.throws(() => structuredClone(read), { name: 'DataCloneError' });

  read.prompt = 'New';
  read.error = 'Added';
  read.formulae[0] = 'B1>1';
  const expected = { type: 'custom', formulae: ['B1>1'], prompt: 'New', error: 'Added' };
  assert.deepEqual(rule, expected);
  assert.deepEqual({ ...read }, expected);
  rule.promptTitle = 'Title';
  delete read.error;
  assert.ok(!('error' in rule) && !('error' in read));
  assert.deepEqual({ ...read }, { ...rule });
  Object.assign(read, { ...read, prompt: 'Last' });
  assert.equal(rule.prompt, 'Last');
  assert.deepEqual(await saved(book), [['C1:C4', 'B1>1']]);
  read.formulae = ['B1>3'];
  assert.deepEqual(rule.formulae, ['B1>3']);
  assert.deepEqual(sheet.getCell('C4').dataValidation, rule);
  read.type = 'whole';
  read.formulae.push('B1+9');
  sheet.dataValidations.add('E1:E2', sheet.getCell('C1').dataValidation);
  assert.deepEqual(await saved(book), [
    ['C1:C4', 'B1>3', 'B1+9'],
    ['E1:E2', 'D1>3', 'D1+9'],
  ]);
  rule.promptTitle = 'Both';
  assert.equal(sheet.getCell('E2').dataValidation.promptTitle, 'Both');
  assert.equal(sheet.dataValidations.add('C2', undefined), undefined);
  assert.equal(sheet.dataValidations.add('H1', undefined), undefined);
  assert.equal(sheet.getCell('C2').dataValidation, undefined);

  // A spread copy is a rule of the caller. Its cells share later edits, and it
  // shares its formulas and dates with the source.
  const date = new Date(Date.UTC(2024, 0, 1));
  sheet.getCell('J1').dataValidation = { type: 'date', formulae: ['$B1', date] };
  const copy = { ...sheet.getCell('J1').dataValidation };
  for (const cell of ['K1', 'K2']) sheet.getCell(cell).dataValidation = copy;
  copy.prompt = 'Shared';
  date.setUTCFullYear(2025);
  for (const cell of ['K1', 'K2']) {
    assert.equal(sheet.getCell(cell).dataValidation.prompt, 'Shared');
    assert.equal(sheet.getCell(cell).dataValidation.formulae[1].getUTCFullYear(), 2025);
  }

  // Putting back what was read is no new formula, whichever cell it came from.
  const own = { type: 'custom', formulae: ['$B2>0'] };
  const [first, second] = [book.addWorksheet(), book.addWorksheet()];
  first.getCell('C2').dataValidation = own;
  second.getCell('C7').dataValidation = first.getCell('C2').dataValidation;
  Object.assign(first.getCell('C2').dataValidation, {
    ...second.getCell('C7').dataValidation,
    prompt: 'Put back',
  });
  assert.equal(own.prompt, 'Put back');
  assert.deepEqual(await saved(book, 3), [['C7', '$B7>0']]);
  // An object that inherits from the record keeps its own fields.
  const derived = Object.create(first.getCell('C2').dataValidation);
  derived.prompt = 'Derived';
  assert.equal(own.prompt, 'Put back');
  // Formulas taken from another rule count from the cell that gets them.
  first.getCell('C8').dataValidation = { type: 'custom', formulae: ['$A8>0'] };
  first.getCell('C8').dataValidation.formulae = first.getCell('C2').dataValidation.formulae;
  second.model = {
    ...second.model,
    dataValidations: { C8: { ...first.getCell('C8').dataValidation } },
  };
  assert.deepEqual(await saved(book, 3), [['C8', '$B2>0']]);

  // A caller can freeze the rule after a read.
  const frozen = { type: 'custom', formulae: ['B1>0'] };
  sheet.getCell('M1').dataValidation = frozen;
  const link = sheet.getCell('M1').dataValidation;
  Object.freeze(frozen);
  assert.equal(link.formulae[0], 'B1>0');
  assert.throws(() => (link.prompt = 'No'), TypeError);
});

test('new formulas of a copied rule count from its own cell', async () => {
  const saved = async (book, index = 1) =>
    validationEntries(await book.xlsx.writeBuffer(), index).map(([sqref, body]) => [
      sqref,
      body.replace(/<.?formula1>/g, '').replace('&gt;', '>'),
    ]);
  const start = async (formula, loaded, range = 'C2') => {
    let book = new Workbook();
    book.addWorksheet().dataValidations.add(range, { type: 'custom', formulae: [formula] });
    book.addWorksheet();
    if (loaded) book = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    return book;
  };
  for (const loaded of [false, true]) {
    const book = await start('$B2>0', loaded);
    const [sheet, target] = book.worksheets;
    for (const row of [3, 4, 7]) {
      const cell = sheet.getCell(`C${row}`);
      cell.dataValidation = { ...sheet.getCell('C2').dataValidation };
      cell.dataValidation.formulae = [`$B${row}>5`];
    }
    // The next copy starts from the new text.
    target.getCell('C9').dataValidation = sheet.getCell('C7').dataValidation;
    assert.deepEqual(await saved(book), [
      ['C2', '$B2>0'],
      ['C3', '$B3>5'],
      ['C4', '$B4>5'],
      ['C7', '$B7>5'],
    ]);
    assert.deepEqual(await saved(book, 2), [['C9', '$B9>5']]);

    // A constant rule has no cell, so relative text can also be typed in place.
    const list = await start('TRUE', loaded);
    const [first, second] = list.worksheets;
    second.getCell('F9').dataValidation = first.getCell('C2').dataValidation;
    const edited = second.getCell('F9').dataValidation;
    edited.formulae[0] = 'INDIRECT(E9)';
    assert.deepEqual(await saved(list, 2), [['F9', 'INDIRECT(E9)']]);
    first.getCell('F9').dataValidation = edited;
    assert.deepEqual((await saved(list)).at(-1), ['F9', 'INDIRECT(E9)']);

    // A record that was read before its formulas were replaced holds typed text.
    const range = await start('B1>0', loaded, 'C1:C4');
    const [from, to] = range.worksheets;
    const read = from.getCell('C3').dataValidation;
    read.formulae = ['B3>9'];
    to.getCell('C3').dataValidation = read;
    assert.deepEqual(await saved(range, 2), [['C3', 'B3>9']]);
  }

  // Areas of one model can share a rule without a relative reference.
  const book = new Workbook();
  const [sheet] = [book.addWorksheet(), book.addWorksheet()];
  const shared = { type: 'custom', formulae: ['TRUE'] };
  for (const range of ['C12:C14', 'C2:C4']) sheet.dataValidations.add(range, shared);
  const copy = new Workbook();
  copy.model = book.model;
  const [first, second] = copy.worksheets;
  const read = first.getCell('C2').dataValidation;
  read.formulae[0] = '$B2>0';
  second.getCell('C2').dataValidation = read;
  assert.deepEqual(await saved(copy, 2), [['C2', '$B2>0']]);
});

test('copied rules check the same relative cells after any mix of copies, reads and transfers', async () => {
  let seed = 11;
  const random = (limit) => {
    seed = (seed * 48271) % 2147483647;
    return seed % limit;
  };
  const cell = () => ({ col: 12 + random(3), row: 12 + random(6) });
  const label = ({ col, row }) => String.fromCharCode(64 + col) + row;
  // Every formula is one relative reference and a number that names its rule.
  const checks = async (book, index) => {
    const result = {};
    for (const [ref, body] of validationEntries(await book.xlsx.writeBuffer(), index + 1)) {
      const formula = /<formula1>([A-Z])(\d+)&gt;(\d+)</.exec(body);
      if (!formula) continue;
      const areas = ref.split(' ').map((area) => area.split(':'));
      const firsts = areas.map(([first]) => [first.charCodeAt(0) - 64, Number(first.slice(1))]);
      const [left, top] = firsts.sort((a, b) => a[0] - b[0] || a[1] - b[1])[0];
      const offset = [formula[1].charCodeAt(0) - 64 - left, Number(formula[2]) - top, formula[3]];
      for (const [first, last = first] of areas)
        for (let col = first.charCodeAt(0); col <= last.charCodeAt(0); col++)
          for (let row = Number(first.slice(1)); row <= Number(last.slice(1)); row++)
            result[String.fromCharCode(col) + row] = offset.join();
    }
    return result;
  };
  for (let round = 0; round < 30; round++) {
    let book = new Workbook();
    const own = Array.from({ length: 2 }, (_, i) => {
      const target = cell();
      return { target, rule: { type: 'custom', formulae: [`${label(target)}>${i}`] } };
    });
    for (const name of ['A', 'B']) book.addWorksheet(name);
    const expected = [{}, {}];
    const steps = [];
    let held;
    for (let step = 0; step < 10; step++) {
      const [from, to] = [random(2), random(2)];
      const [source, target] = [book.worksheets[from], book.worksheets[to]];
      const [a, b] = [label(cell()), cell()];
      const kind = step ? random(9) : 0;
      steps.push([kind, from, to, a, label(b)].join(' '));
      if (kind < 2) {
        const id = random(2);
        const { target: reference, rule } = own[id];
        const last = { col: b.col, row: b.row + random(4) };
        target.dataValidations.add(`${label(b)}:${label(last)}`, rule);
        for (let row = b.row; row <= last.row; row++)
          expected[to][label({ ...b, row })] = [
            reference.col - b.col,
            reference.row - b.row,
            id,
          ].join();
      } else if (kind < 5) {
        const read = source.getCell(a).dataValidation;
        target.getCell(label(b)).dataValidation = kind === 2 && read ? { ...read } : read;
        expected[to][label(b)] = expected[from][a];
      } else if (kind === 5) {
        // A record that was read earlier keeps its meaning.
        if (held) {
          target.getCell(label(b)).dataValidation = held.read;
          expected[to][label(b)] = held.offset;
        }
        held = { read: source.getCell(a).dataValidation, offset: expected[from][a] };
      } else if (kind === 6) {
        source.getCell(a).dataValidation = undefined;
        expected[from][a] = undefined;
        JSON.stringify(target.dataValidations.model);
      } else if (kind === 7) {
        target.dataValidations.model = { ...source.dataValidations.model };
        expected[to] = { ...expected[from] };
      } else {
        const next = new Workbook();
        if (random(2)) next.model = book.model;
        else await next.xlsx.load(await book.xlsx.writeBuffer());
        book = next;
      }
      for (const index of [0, 1])
        assert.deepEqual(
          Object.entries(await checks(book, index)).sort(),
          Object.entries(expected[index])
            .filter(([, offset]) => offset)
            .sort(),
          `round ${round}, sheet ${index}: ${steps.join(', ')}`,
        );
    }
  }
});
