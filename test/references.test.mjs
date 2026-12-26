import test from 'node:test';
import assert from 'node:assert/strict';
import { rewriteReferences } from '../lib/core/references.js';
import { ReferenceMoves } from '../lib/core/reference-moves.js';
import { translateFormula } from '../lib/core/translate.js';

const listed = (formula) => {
  const found = [];
  const same = rewriteReferences(formula, (reference) => {
    const { sheet, kind, start, end } = reference;
    found.push([sheet, kind, formula.slice(start, end)]);
    return undefined;
  });
  assert.equal(same, formula);
  return found;
};

test('the walker reports every reference once, with its sheet name', () => {
  assert.deepEqual(listed("A1+$B$2:c3+SUM(B:$C,3:$5)+Data!D4+'It''s A1'!E5:F6"), [
    [undefined, 'cell', 'A1'],
    [undefined, 'cell', '$B$2:c3'],
    [undefined, 'column', 'B:$C'],
    [undefined, 'row', '3:$5'],
    ['Data', 'cell', 'D4'],
    ["'It''s A1'", 'cell', 'E5:F6'],
  ]);
});

test('3D spans, other workbooks and lost sheets stay part of the sheet name', () => {
  assert.deepEqual(
    listed(
      "Jan:Mar!A1+A1:B2!C3+'Q1:Q2'!A:B+[1]Data!A1+[Book.xlsx]A1:B2!1:2+'[b.xlsx]S'!A1+#REF!A1",
    ),
    [
      ['Jan:Mar', 'cell', 'A1'],
      ['A1:B2', 'cell', 'C3'],
      ["'Q1:Q2'", 'column', 'A:B'],
      ['[1]Data', 'cell', 'A1'],
      ['[Book.xlsx]A1:B2', 'row', '1:2'],
      ["'[b.xlsx]S'", 'cell', 'A1'],
      ['#REF', 'cell', 'A1'],
    ],
  );
  // A reference without a name before the mark means the sheet that uses a defined name.
  assert.deepEqual(listed('!$A$1'), [['', 'cell', '$A$1']]);
});

test('operators around a reference do not belong to it', () => {
  assert.deepEqual(listed('A1#+@B2+_xlfn.ANCHORARRAY(C3)+A1:INDEX(D:D,2)+-E5%'), [
    [undefined, 'cell', 'A1'],
    [undefined, 'cell', 'B2'],
    [undefined, 'cell', 'C3'],
    [undefined, 'cell', 'A1'],
    [undefined, 'column', 'D:D'],
    [undefined, 'cell', 'E5'],
  ]);
  assert.deepEqual(listed('A1 : B2 C3:D4'), [
    [undefined, 'cell', 'A1 : B2'],
    [undefined, 'cell', 'C3:D4'],
  ]);
  assert.deepEqual(listed('#REF!+B2+#N/A+#DIV/0!+C3'), [
    [undefined, 'cell', 'B2'],
    [undefined, 'cell', 'C3'],
  ]);
});

test('text, names, functions and structured references are not reported', () => {
  for (const formula of [
    '"A1"&"say ""B2"""',
    'LOG10(1)+Rate1x+A1_+Total.A1+TRUE+AAAA1+XFE1+A1048577+A01',
    "Table1[A1]+Table1[[#This Row],[B2]:[C3]]+Table1[Cost '[ Q1]",
    'A : B+$C: D+A:ZZZ+1:1048577',
    '{1,2;3,4}+1.5E3+12345678:3',
    "'A1:B2'",
    '"A1',
    '[A1',
    "'A1",
    '',
  ])
    assert.deepEqual(listed(formula), [], formula);
});

test('a formula keeps its text and identity until a callback returns a new one', () => {
  const formula = 'a1+Data!$b$2:c3';
  assert.equal(
    rewriteReferences(formula, () => undefined),
    formula,
  );
  assert.equal(
    rewriteReferences(formula, ({ sheet }) => (sheet ? '#REF!' : undefined)),
    'a1+Data!#REF!',
  );
  assert.equal(
    rewriteReferences(formula, ({ sheet }) => (sheet ? undefined : 'Z9')),
    'Z9+Data!$b$2:c3',
  );
});

test('a second sheet name in a range is not mistaken for a sheet span', () => {
  assert.deepEqual(listed('Data!A1:Data!B2'), [
    ['Data', 'cell', 'A1'],
    ['Data', 'cell', 'B2'],
  ]);
  assert.equal(translateFormula('SUM(Data!A1:Data!B2)', 1, 1), 'SUM(Data!B2:Data!C3)');
});

const rows = (start, remove, insert) => ({ axis: 'row', start, remove, insert });
const columns = (start, remove, insert) => ({ axis: 'column', start, remove, insert });
const moved = (formula, lines, own = true) =>
  new ReferenceMoves('Data', lines).formula(formula, own);

test('inserted rows move cells and grow the ranges around them', () => {
  const lines = rows(5, 0, 2);
  assert.equal(moved('A4+A5+$B$6+C$7', lines), 'A4+A7+$B$8+C$9');
  // Before the first row a range moves, inside it grows, and after the last row it stays.
  assert.equal(
    moved('SUM(A5:A9)+SUM(A4:A9)+SUM(A1:A4)', lines),
    'SUM(A7:A11)+SUM(A4:A11)+SUM(A1:A4)',
  );
  assert.equal(
    moved('SUM(5:6,$4:$5,1:4,A:C,1:1048576)', lines),
    'SUM(7:8,$4:$7,1:4,A:C,1:1048576)',
  );
});

test('deleted rows shrink ranges, and a reference without a row left is lost', () => {
  const lines = rows(5, 3, 0);
  assert.equal(moved('A4+A5+A7+A8', lines), 'A4+#REF!+#REF!+A5');
  assert.equal(
    moved('SUM(A5:A7)+SUM(A6:A9)+SUM(A1:A6)+SUM(A1:A9)', lines),
    'SUM(#REF!)+SUM(A5:A6)+SUM(A1:A4)+SUM(A1:A6)',
  );
  assert.equal(moved('SUM(6:6)+SUM(4:5)', lines), 'SUM(#REF!)+SUM(4:4)');
});

test('columns follow the same rule', () => {
  assert.equal(
    moved('B1+$C$1+SUM(B2:D9)+SUM(C:C)+SUM(A:XFD)+SUM(3:4)', columns(3, 0, 1)),
    'B1+$D$1+SUM(B2:E9)+SUM(D:D)+SUM(A:XFD)+SUM(3:4)',
  );
  assert.equal(moved('SUM(B:D)+C1+D1', columns(3, 1, 0)), 'SUM(B:C)+#REF!+C1');
});

test('replaced lines stay in place, and only the others are inserted or deleted', () => {
  assert.equal(moved('A5+A6+A7', rows(5, 2, 2)), 'A5+A6+A7');
  assert.equal(moved('A5+A6+A7+SUM(A5:A7)', rows(5, 2, 3)), 'A5+A6+A8+SUM(A5:A8)');
  assert.equal(moved('A5+A6+A7+SUM(A5:A7)', rows(5, 2, 1)), 'A5+#REF!+A6+SUM(A5:A6)');
});

test('a sheet name decides whether a reference counts', () => {
  const lines = rows(1, 0, 1);
  assert.equal(
    moved("A1+Data!A1+DATA!A1+'data'!A1+Other!A1", lines),
    "A2+Data!A2+DATA!A2+'data'!A2+Other!A1",
  );
  assert.equal(moved("A1+Data!A1:B2+'Other'!A1", lines, false), "A1+Data!A2:B3+'Other'!A1");
  assert.equal(moved('Data!A1', rows(1, 1, 0), false), 'Data!#REF!');
  const quoted = "'It''s'!A1+It!A1";
  assert.equal(new ReferenceMoves("It's", lines).formula(quoted, false), "'It''s'!A2+It!A1");
  const others = "Data:Other!A1+'Data:Other'!A1+[1]Data!A1+'[x.xlsx]Data'!A1+#REF!A1+!A1";
  assert.equal(moved(others, lines), others);
});

test('a reference cannot pass the end of the sheet', () => {
  assert.equal(moved('A1048575+A1048576', rows(5, 0, 1)), 'A1048576+#REF!');
  assert.equal(moved('SUM(A9:A1048576,2:1048576)', rows(5, 0, 3)), 'SUM(A12:A1048576,2:1048576)');
  assert.equal(moved('SUM(A1048575:A1048576)', rows(5, 0, 1)), 'SUM(A1048576:A1048576)');
  assert.equal(moved('SUM(A1048575:A1048576)', rows(5, 0, 2)), 'SUM(#REF!)');
  assert.equal(moved('XFC1+XFD1', columns(1, 0, 1)), 'XFD1+#REF!');
});

test('a range written from its end to its start keeps that order', () => {
  assert.equal(moved('SUM(B9:A5)', rows(6, 0, 1)), 'SUM(B10:A5)');
  assert.equal(moved('SUM(B9:A5)', rows(5, 1, 0)), 'SUM(B8:A5)');
});

test('an unchanged formula stays the same text', () => {
  const formula = 'a1+sum(b2 : c3)+Data!d4';
  assert.equal(moved(formula, rows(9, 1, 0)), formula);
  assert.equal(moved(formula, rows(4, 0, 1)), 'a1+sum(b2 : c3)+Data!D5');
  assert.equal(
    moved('A9#+@A9+"A9"+LOG9(A9)+T[A9]', rows(9, 0, 1)),
    'A10#+@A10+"A9"+LOG9(A10)+T[A9]',
  );
});
