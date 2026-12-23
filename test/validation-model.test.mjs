import assert from 'node:assert/strict';
import test from 'node:test';
import { Workbook } from 'excelts';

const list = () => ({ type: 'list', formulae: ['"Red,Blue"'] });
const hint = () => ({ type: 'any', prompt: 'Choose a color' });

test('a held validation map follows cell assignment, replacement, removal and deletion', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  const rules = sheet.dataValidations;
  const map = rules.model;
  assert.equal(map, rules.model);
  const rule = list();
  map.A1 = rule;
  assert.equal(sheet.getCell('A1').dataValidation, rule);
  sheet.getCell('C2').dataValidation = hint();
  assert.deepEqual(map.C2, hint());
  map.A1 = hint();
  assert.deepEqual(rules.find('A1'), hint());
  rules.remove('C2');
  assert.ok(Object.hasOwn(map, 'C2'));
  assert.equal(map.C2, undefined);
  delete map.A1;
  assert.equal(rules.find('A1'), undefined);
  assert.deepEqual(Object.keys(map), ['C2']);
  const restored = new Workbook();
  restored.model = book.model;
  assert.ok(Object.hasOwn(restored.getWorksheet().dataValidations.model, 'C2'));
  const copy = await new Workbook().xlsx.load(await restored.xlsx.writeBuffer());
  assert.deepEqual(copy.getWorksheet().dataValidations.model, { C2: { type: 'any' } });
});

test('replacing a validation map validates the full input before detaching previous handles', () => {
  const sheet = new Workbook().addWorksheet();
  const rules = sheet.dataValidations;
  const old = rules.model;
  old.A1 = list();
  for (const invalid of [
    { B1: list(), XFE1: list() },
    { A2: list(), B1: { type: 'list', formulae: [] } },
    { A1: list(), 'A1:A4': hint() },
    null,
    [],
  ]) {
    assert.throws(() => {
      rules.model = invalid;
    });
    assert.equal(rules.model, old);
    assert.deepEqual(old, { A1: list() });
  }
  const rule = hint();
  const replacement = { B2: rule };
  rules.model = replacement;
  const current = rules.model;
  assert.notEqual(current, old);
  assert.equal(current.B2, rule);
  old.B2 = list();
  delete old.A1;
  assert.deepEqual(current, { B2: hint() });
  current.B2.prompt = 'New prompt';
  assert.equal(rule.prompt, 'New prompt');
  assert.equal(old.B2.type, 'list');
  rules.model = {};
  assert.deepEqual(rules.model, {});
});

test('direct validation map edits preserve sparse ranges and reject unsafe keys and descriptors', () => {
  const sheet = new Workbook().addWorksheet();
  const rules = sheet.dataValidations;
  const map = rules.model;
  map['A1:C1048576'] = list();
  map.B4 = hint();
  assert.deepEqual(rules.find('C1048576'), list());
  assert.equal(sheet.findRow(1048576), undefined);
  assert.equal(Object.keys(map).length, 5);
  assert.ok('B4' in map);
  for (const key of ['__proto__', 'constructor', 'XFE1', 'A0', 'Sheet!A1', Symbol('x')])
    assert.throws(() => {
      map[key] = list();
    });
  assert.throws(() => Object.defineProperty(map, 'D4', { value: list() }));
  assert.throws(() => Object.setPrototypeOf(map, null));
  assert.throws(() => Object.preventExtensions(map));
  assert.throws(() => {
    map.B4 = { type: 'custom', formulae: [] };
  });
  assert.deepEqual(rules.find('B4'), hint());
  delete map.B4;
  assert.equal('B4' in map, false);
  assert.equal(rules.find('B4'), undefined);
  assert.deepEqual(rules.find('B5'), list());
});

test('map replacement rejects inherited addresses and symbols without clearing live entries', () => {
  const rules = new Workbook().addWorksheet().dataValidations;
  const held = rules.model;
  held.B3 = list();
  for (const input of [
    Object.create({ A1: hint() }),
    { [Symbol('A1')]: list() },
    JSON.parse('{"__proto__":{}}'),
    { $A$1: list() },
  ]) {
    assert.throws(() => {
      rules.model = input;
    });
    assert.equal(rules.model, held);
    assert.deepEqual(rules.model.B3, list());
  }
  const clean = Object.create(null);
  clean.C2 = hint();
  rules.model = clean;
  assert.deepEqual(rules.model, { C2: hint() });
});

function whole() {
  return { type: 'whole', operator: 'between', formulae: [1, 10], allowBlank: true };
}

test('worksheet copies retain whole rules and arrays independently across sparse regions', () => {
  const source = new Workbook().addWorksheet('Rules');
  const rule = whole();
  source.dataValidations.add('A1:A1048576', rule);
  source.getCell('A5').dataValidation = list();
  source.getCell('B1').dataValidation = rule;
  source.getCell('C1').dataValidation = { ...rule };
  source.getCell('D1').dataValidation = whole();
  const model = structuredClone(source.model);
  const map = model.dataValidations;
  assert.equal(map['A1:A4'], map.B1);
  assert.equal(map['A6:A1048576'], map.B1);
  assert.notEqual(map.C1, map.B1);
  assert.equal(map.C1.formulae, map.B1.formulae);
  assert.notEqual(map.D1.formulae, map.B1.formulae);
  const copy = new Workbook().addWorksheet('Rules');
  copy.model = model;
  const first = copy.getCell('A1').dataValidation;
  first.allowBlank = false;
  first.formulae[1] = 20;
  assert.equal(copy.dataValidations.find('A1048576'), first);
  assert.equal(copy.findRow(1048576), undefined);
  assert.equal(copy.getCell('B1').dataValidation, first);
  assert.deepEqual(copy.getCell('C1').dataValidation, { ...whole(), formulae: [1, 20] });
  assert.deepEqual(copy.getCell('D1').dataValidation, whole());
  assert.deepEqual(copy.getCell('A5').dataValidation, list());
  assert.deepEqual(map.B1, whole());
  assert.deepEqual(rule, whole());
});

test('workbook models keep shared validation dates across different arrays and sheets', () => {
  const source = new Workbook();
  const date = new Date(Date.UTC(2020, 0, 1));
  const rule = { type: 'date', operator: 'lessThan', formulae: [date] };
  source.addWorksheet('One').dataValidations.add('A1', rule);
  const other = source.addWorksheet('Two').dataValidations;
  other.add('B2', rule);
  other.add('C2', { ...rule, formulae: [date] });
  other.add('D2', structuredClone(rule));
  const model = source.model;
  const entries = model.worksheets[1].dataValidations;
  assert.equal(model.worksheets[0].dataValidations.A1, entries.B2);
  assert.notEqual(entries.B2, rule);
  assert.notEqual(entries.B2.formulae, entries.C2.formulae);
  assert.equal(entries.B2.formulae[0], entries.C2.formulae[0]);
  assert.notEqual(entries.C2.formulae[0], date);
  Object.freeze(entries.B2.formulae);
  Object.freeze(entries.B2);
  const copy = new Workbook();
  copy.model = model;
  const first = copy.getWorksheet('One').getCell('A1').dataValidation;
  const second = copy.getWorksheet('Two').dataValidations.model;
  first.formulae[0].setUTCFullYear(2025);
  first.prompt = 'Later';
  assert.equal(first, second.B2);
  assert.equal(second.C2.formulae[0].getUTCFullYear(), 2025);
  assert.equal(second.C2.prompt, undefined);
  assert.equal(second.D2.formulae[0].getUTCFullYear(), 2020);
  assert.equal(entries.B2.formulae[0].getUTCFullYear(), 2020);
  assert.equal(date.getUTCFullYear(), 2020);
  assert.notEqual(source.model.worksheets[1].dataValidations.B2, entries.B2);
});

test('a transfer reads shared validation fields and array elements only once', () => {
  const sheet = new Workbook().addWorksheet('Rules');
  let flags = 0;
  let bounds = 0;
  const rule = whole();
  Object.defineProperty(rule, 'allowBlank', { get: () => (++flags, true) });
  Object.defineProperty(rule.formulae, '1', { get: () => (++bounds, 10) });
  const rules = { A1: rule, B2: rule, C3: { ...whole(), formulae: rule.formulae } };
  sheet.dataValidations.model = rules;
  flags = bounds = 0;
  const model = sheet.model;
  assert.deepEqual([flags, bounds], [1, 1]);
  flags = bounds = 0;
  model.dataValidations = rules;
  const copy = new Workbook().addWorksheet('Rules');
  copy.model = model;
  assert.deepEqual([flags, bounds], [1, 1]);
  assert.equal(copy.dataValidations.find('A1'), copy.dataValidations.find('B2'));
  assert.equal(copy.dataValidations.find('A1').formulae, copy.dataValidations.find('C3').formulae);
});

test('reused validation arrays cannot bypass type or count checks or replace live state on failure', () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Rules');
  sheet.dataValidations.add('A1', list());
  const model = book.model;
  const date = { type: 'date', operator: 'equal', formulae: [new Date(0)] };
  for (const [first, second] of [
    [date, { ...date, type: 'whole' }],
    [whole(), { ...whole(), operator: 'equal' }],
    [whole(), { type: 'any' }],
    [whole(), { ...whole(), prompt: 123 }],
  ]) {
    model.worksheets[0].dataValidations = {
      A1: first,
      B1: { ...second, formulae: first.formulae },
    };
    assert.throws(() => {
      book.model = model;
    }, /validation|Expected a string/i);
    assert.equal(book.getWorksheet(), sheet);
    assert.deepEqual(sheet.dataValidations.find('A1'), list());
  }
});

test('empty formula arrays stay shared without creating formulae on unrestricted rules', () => {
  const source = new Workbook().addWorksheet('Rules');
  const formulae = [];
  source.dataValidations.model = {
    A1: { type: 'any', formulae },
    B1: { type: 'any', formulae },
    C1: { type: 'any' },
    D1: undefined,
  };
  const copy = new Workbook().addWorksheet('Rules');
  copy.model = source.model;
  const map = copy.dataValidations.model;
  assert.notEqual(map.A1, map.B1);
  assert.equal(map.A1.formulae, map.B1.formulae);
  assert.notEqual(map.A1.formulae, formulae);
  assert.equal(Object.hasOwn(map.C1, 'formulae'), false);
  assert.equal(Object.hasOwn(map, 'D1'), true);
  assert.equal(map.D1, undefined);
});
