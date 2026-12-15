import test from 'node:test';
import assert from 'node:assert/strict';
import { translateFormula } from '../dist/core/translate.js';

test('translates relative and absolute A1 references', () => {
  assert.equal(translateFormula('=A1+$B2+C$3+$D$4', 2, 1), '=B3+$B4+D$3+$D$4');
});

test('translates ranges and quoted references safely', () => {
  assert.equal(
    translateFormula('=SUM(A1:B2)+"A1 ""B2"""+\'Sheet 1\'!$A1', 1, 1),
    '=SUM(B2:C3)+"A1 ""B2"""+\'Sheet 1\'!$A2',
  );
});

test('preserves names, functions, structured refs and sheet-like prefixes', () => {
  assert.equal(
    translateFormula('=LOG10(A1)+A1!B2+Table1[A1]+MyName', 1, 1),
    '=LOG10(B2)+A1!C3+Table1[A1]+MyName',
  );
});

test('returns #REF! for shifted references beyond grid', () => {
  assert.equal(translateFormula('=XFD1+A1', 0, 1), '=#REF!+B1');
});

test('preserves escaped sheet names, long identifiers, Unicode and out-of-grid names', () => {
  const name = 'x'.repeat(7900) + 'A1';
  const expression = `'O''Neil A1'!A1+ΔA1+ZZZ1+A1048577+Table[[A1]:[C3]]+${name}`;
  assert.equal(translateFormula(expression, 1, 1), expression.replace('!A1', '!B2'));
});
