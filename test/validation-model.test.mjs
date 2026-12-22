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
