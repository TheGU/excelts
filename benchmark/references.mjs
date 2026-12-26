import assert from 'node:assert/strict';
import ExcelTS from '../lib/index.js';

// Insert rows with and without moving references, over separate and shared formulas.
const columns = ['C', 'D', 'E', 'F'];

function build(sheets, formulas, shared) {
  const workbook = new ExcelTS.Workbook();
  const rows = formulas / sheets / columns.length;
  const texts = (row) => [
    `A${row}*B${row}`,
    `SUM($C$1:C${row})`,
    `IF(ISBLANK(A${row}),"",D${row}/$D$${rows})`,
    `VLOOKUP(A${row},'Sheet 1'!$A$1:$F$${rows},3,FALSE)`,
  ];
  for (let index = 1; index <= sheets; index++) {
    const sheet = workbook.addWorksheet(`Sheet ${index}`);
    for (let row = 1; row <= rows; row++)
      texts(row).forEach((formula, i) => {
        const letter = columns[i];
        const cell = sheet.getCell(row, i + 3);
        if (!shared) cell.value = { formula };
        else if (row > 1) cell.value = { sharedFormula: `${letter}1` };
        else cell.value = { formula, shareType: 'shared', ref: `${letter}1:${letter}${rows}` };
      });
  }
  return workbook;
}

function measure(label, workbook, edits, adjust) {
  workbook.adjustReferences = adjust;
  const sheet = workbook.getWorksheet('Sheet 1');
  const start = process.cpuUsage();
  const clock = performance.now();
  for (let i = 0; i < edits; i++) sheet.insertRow(10 + i, []);
  const elapsed = performance.now() - clock;
  const { user, system } = process.cpuUsage(start);
  if (adjust) {
    const last = sheet.rowCount;
    assert.equal(sheet.getCell(last, 4).formula, `SUM($C$1:C${last})`);
    const { formula } = workbook.worksheets.at(-1).getCell('F1');
    assert.equal(formula, `VLOOKUP(A1,'Sheet 1'!$A$1:$F$${last},3,FALSE)`);
  }
  const cpu = ((user + system) / 1000).toFixed(0);
  console.log(
    `${label}, ${adjust ? 'adjusted' : 'unchanged'}: ${elapsed.toFixed(0)} ms, CPU ${cpu} ms`,
  );
}

for (const shared of [false, true]) {
  const kind = shared ? 'shared' : 'separate';
  for (const adjust of [false, true]) {
    const many = build(10, 100_000, shared);
    measure(`1 insert, 100,000 ${kind} formulas in 10 sheets`, many, 1, adjust);
    const one = build(1, 10_000, shared);
    measure(`100 inserts, 10,000 ${kind} formulas in 1 sheet`, one, 100, adjust);
  }
}
