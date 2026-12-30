#!/usr/bin/env node
// Compare time of day data validation across ExcelJS 4.4.0 and ExcelTS.
// Usage: node test/compare-validation-time.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('@thegu/excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const name = (Library) => (Library === ExcelJS ? 'ExcelJS' : 'ExcelTS');
const rules = [
  { type: 'time', formulae: [0.25, 0.75], allowBlank: true },
  { type: 'time', operator: 'greaterThan', formulae: ['TIME(10,0,0)'] },
  { type: 'time', operator: 'lessThan', formulae: ['$A$1'] },
];

function populate(sheet) {
  rules.forEach(
    (rule, index) => (sheet.getCell(`B${index + 1}`).dataValidation = structuredClone(rule)),
  );
}

function check(sheet, { strings = false, edited = false, label = 'sheet' } = {}) {
  rules.forEach((rule, index) => {
    const expected = structuredClone(rule);
    if (strings && index === 0) {
      expected.formulae = ['0.25', '0.75'];
      expected.operator = 'between';
    }
    if (edited && index === 0) expected.formulae = ['0.25', '0.8'];
    assert.deepEqual(
      sheet.getCell(`B${index + 1}`).dataValidation,
      expected,
      `${label} B${index + 1}`,
    );
  });
}

function fresh(Library, date1904) {
  const book = new Library.Workbook();
  book.properties.date1904 = date1904;
  populate(book.addWorksheet('Rules'));
  check(book.getWorksheet('Rules'));
  return book;
}

async function streamBytes(Library, date1904) {
  const book = new Library.stream.xlsx.WorkbookWriter();
  // The ExcelJS streaming writer always writes the 1900 calendar.
  if (Library === ExcelTS) book.properties.date1904 = date1904;
  const sheet = book.addWorksheet('Rules');
  populate(sheet);
  sheet.commit();
  await book.commit();
  return book.stream.read();
}

let modelTransfers = 0;
let documentReads = 0;
let secondSaves = 0;
for (const date1904 of [false, true]) {
  if (!referenceOnly) {
    for (const [source, reloaded] of [
      [fresh(ExcelJS, date1904), false],
      [
        await new ExcelJS.Workbook().xlsx.load(await fresh(ExcelJS, date1904).xlsx.writeBuffer()),
        true,
      ],
    ]) {
      for (const kind of ['worksheet', 'workbook']) {
        const target = new ExcelTS.Workbook();
        if (kind === 'workbook') target.model = structuredClone(source.model);
        else
          target.addWorksheet('Rules').model = structuredClone(source.getWorksheet('Rules').model);
        check(target.getWorksheet('Rules'), {
          strings: reloaded,
          label: `ExcelJS ${kind} model (${reloaded ? 'reloaded' : 'fresh'}), 1904=${date1904}`,
        });
        modelTransfers++;
      }
    }
  }

  for (const Writer of libraries) {
    const cases = [
      [
        `${name(Writer)} document writer`,
        await fresh(Writer, date1904).xlsx.writeBuffer(),
        date1904,
      ],
      [
        `${name(Writer)} streaming writer`,
        await streamBytes(Writer, date1904),
        Writer === ExcelTS && date1904,
      ],
    ];
    for (const [source, bytes, calendar] of cases) {
      for (const Reader of libraries) {
        const loaded = await new Reader.Workbook().xlsx.load(bytes);
        assert.equal(Boolean(loaded.properties.date1904), calendar, source);
        check(loaded.getWorksheet('Rules'), {
          strings: true,
          label: `${source} -> ${name(Reader)}, 1904=${date1904}`,
        });
        loaded.getWorksheet('Rules').getCell('B1').dataValidation.formulae[1] = '0.8';
        const saved = await loaded.xlsx.writeBuffer();
        for (const Final of libraries) {
          const again = await new Final.Workbook().xlsx.load(saved);
          check(again.getWorksheet('Rules'), {
            strings: true,
            edited: true,
            label: `${source} -> ${name(Reader)} -> ${name(Final)} second save`,
          });
          secondSaves++;
        }
        documentReads++;
      }
    }
  }
}
console.log(
  `Verified time validations in both calendar modes: ${modelTransfers} ExcelJS model transfers, ${documentReads} document reads, ${secondSaves} edited second saves.`,
);
