// One rule, lookup or merge per row must not scan the rest of a long sheet.
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
const count = 50000;
const sheet = new Workbook().addWorksheet('Loops');
const time = (work) => {
  const start = performance.now();
  work();
  const elapsed = performance.now() - start;
  // Each scan of the whole sheet took more than 15 seconds here in total.
  assert(elapsed < 5000, `took ${Math.round(elapsed)} ms`);
  return Math.round(elapsed) + ' ms';
};
const rule = { type: 'list', formulae: ['"Yes,No"'] };
const rules = time(() => {
  for (let n = 1; n <= count; n++) sheet.getCell(n, 1).dataValidation = rule;
});
const lookups = time(() => {
  for (let n = 1; n <= count; n++) assert.equal(sheet.getCell(n, 2).dataValidation, undefined);
});
const merges = time(() => {
  for (let n = 1; n <= count; n += 5) sheet.mergeCells(n, 3, n + 1, 4);
});
assert.equal(sheet.getCell(count, 1).dataValidation, rule);
assert.equal(sheet.getCell('D2').master, sheet.getCell('C1'));
assert.equal(sheet.model.merges.length, count / 5);
console.log(
  `${process.version} verified ${count} rules in ${rules}, ${count} lookups in ${lookups}`,
  `and ${count / 5} merges in ${merges}`,
);
