// The README overwrites A3 before checking the original getter. Capture each
// result in its own grid so both can be checked on disk.
export function addFormulaExamples(book) {
  for (const [name, formula] of [
    ['Sum', 'A1+A2'],
    ['Function', 'SUM(A1,A2)'],
  ]) {
    const sheet = book.addWorksheet(name);
    sheet.getCell('A1').value = 3;
    sheet.getCell('A2').value = 4;
    sheet.getCell('A3').value = { formula, result: 7 };
  }
  const manual = book.addWorksheet('Manual');
  manual.getCell('A1').value = 10;
  manual.getCell('B1').value = 10;
  manual.getCell('A2').value = { formula: 'A1', result: 10, shareType: 'shared', ref: 'A2:B3' };
  manual.getCell('B2').value = { sharedFormula: 'A2', result: 10 };
  const types = book.addWorksheet('Types');
  types.getCell('A1').value = 10;
  types.getCell('B1').value = 10;
  types.getCell('A3').value = { formula: 'A1', result: 10, shareType: 'shared', ref: 'A3:B3' };
  types.getCell('B3').value = { sharedFormula: 'A3', result: 10 };
  const array = book.addWorksheet('Array');
  array.getCell('A1').value = 10;
  array.getCell('A2').value = { formula: 'A1', result: 10, shareType: 'array', ref: 'A2:B3' };
  if (typeof manual.fillFormula !== 'function') return false;
  const flat = book.addWorksheet('Flat');
  flat.getCell('A1').value = 1;
  flat.fillFormula('A2:A10', 'A1+1', [2, 3, 4, 5, 6, 7, 8, 9, 10]);
  const callback = book.addWorksheet('Callback');
  callback.getCell('A1').value = 1;
  callback.fillFormula('A2:A100', 'A1+1', (row, _col) => row);
  const filled = book.addWorksheet('Filled');
  filled.getCell('A1').value = 1;
  filled.fillFormula('A2:B3', 'A1', [1, 1, 1, 1], 'array');
  return true;
}
