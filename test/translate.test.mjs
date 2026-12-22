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

test('whole axes shift each relative end and validate grid boundaries', () => {
  assert.equal(translateFormula('SUM(A:B,$D:E,1:3,$5:7)', 2, 1), 'SUM(B:C,$D:F,3:5,$5:9)');
  assert.equal(
    translateFormula('COUNT($A:$B,$2:$3,Sheet1!a:c)', 3, 2),
    'COUNT($A:$B,$2:$3,Sheet1!C:E)',
  );
  assert.equal(
    translateFormula('A:A+1:1+XFD:XFD+1048576:1048576', 1, 1),
    'B:B+2:2+#REF!:#REF!+#REF!:#REF!',
  );
  assert.equal(translateFormula('SUM(A:B,1:2)', -1, -1), 'SUM(#REF!:A,#REF!:1)');
  const untouched = 'SUM("A:B",Table[[A:B]:[C:D]],A:ZZZ,1:1048577,Name.A:B,A:B_name,Δ1:2)';
  assert.equal(translateFormula(untouched, 2, 2), untouched);
});

test('3D sheet spans keep their names when they look like cells or axes', () => {
  assert.equal(
    translateFormula("SUM(A1:B2!C3,A:B!C:D,1:2!3:4,'Jan 1:Mar 1'!A1:B2)", 1, 1),
    "SUM(A1:B2!D4,A:B!D:E,1:2!4:5,'Jan 1:Mar 1'!B2:C3)",
  );
  assert.equal(
    translateFormula('SUM([Book.xlsx]A1:B2!$C3,A1:Δ!A1,Jan:Mar!B$5)', 1, 1),
    'SUM([Book.xlsx]A1:B2!$C4,A1:Δ!B2,Jan:Mar!C$5)',
  );
});

test('spaced axes stay fixed while cells and intersecting ranges shift independently', () => {
  assert.equal(
    translateFormula('SUM(A : B,$D: E,1 :3,$5 : 7,A1 : B2,C:D 2:3)', 1, 1),
    'SUM(A : B,$D: E,1 :3,$5 : 7,B2 : C3,D:E 3:4)',
  );
  assert.equal(
    translateFormula("SUM('Budget A1'!A1 : B2, A1:B3 B1:C4)", 1, 1),
    "SUM('Budget A1'!B2 : C3, B2:C4 C2:D5)",
  );
  assert.equal(
    translateFormula('SUM(A1 : $B$2,A : B,"C4",Table1[Q1 : Q2])', -1, -1),
    'SUM(#REF! : $B$2,A : B,"C4",Table1[Q1 : Q2])',
  );
});

test('escaped brackets in table headers stay literal and do not absorb later references', () => {
  for (const ref of [
    "Table1[Cost '[ Q1]",
    "Table1[Cost '] Q1]",
    "Table1[[#Headers],[O''Brien '[ Q1]]",
    "Table1[Final '']",
    "Table1[Cost '''[ Q1]",
    "Table1[[Cost '] Q1]:[Cost '[ Q2]]",
  ]) {
    assert.equal(
      translateFormula('SUM(' + ref + ',C1,$C1,C$1)', 1, 1),
      'SUM(' + ref + ',D2,$C2,D$1)',
    );
  }
});

test('Unicode name boundaries include supplementary letters and combining marks', () => {
  for (const name of ['𐐀A1', 'A1𐐀', 'A1\u0301', 'e\u0301A1', 'x𝟙A1', 'A1𝟙']) {
    assert.equal(
      translateFormula(`SUM(${name},A1,$A1,A$1,"A1")`, 1, 1),
      `SUM(${name},B2,$A2,B$1,"A1")`,
    );
  }
  assert.equal(
    translateFormula('SUM(A1:e\u0301!B2,[2]A1:𐐀!C3,𐐀A:B,A:B𐐀,A:B)', 1, 1),
    'SUM(A1:e\u0301!C3,[2]A1:𐐀!D4,𐐀A:B,A:B𐐀,B:C)',
  );
});

test('external workbook qualifiers preserve their text while references shift', () => {
  assert.equal(
    translateFormula(
      "SUM([1]A1!B2,[2]A1:B2!C3,'[Book.xlsx]Q1 2025'!B2,'[Book.xlsx]Q2''25'!$C3)",
      1,
      1,
    ),
    "SUM([1]A1!C3,[2]A1:B2!D4,'[Book.xlsx]Q1 2025'!C3,'[Book.xlsx]Q2''25'!$C4)",
  );
});
