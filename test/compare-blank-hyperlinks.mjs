// Compare explicitly blank hyperlink labels and absent hyperlink sources.
// Usage: node test/compare-blank-hyperlinks.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';

const referenceOnly = process.argv.includes('--reference');
const prefix = process.argv.find((arg, index) => index > 1 && arg !== '--reference');
if (!prefix) throw new Error('Pass the isolated ExcelJS package path');
const ref = createRequire(resolve(prefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ExcelJS = ref('exceljs');
const ExcelTS = referenceOnly ? undefined : (await import('excelts')).default;
const libraries = ExcelTS ? [ExcelJS, ExcelTS] : [ExcelJS];
const labels = ['bare', 'str', 'inline'];
const target = 'https://example.test/blank';
const tooltip = 'blank label tip';

async function inputBytes(kind) {
  const book = new ExcelJS.Workbook();
  book.addWorksheet('Data').getCell('A1').value = {
    text: 'placeholder',
    hyperlink: target,
    tooltip,
  };
  const files = unzipSync(await book.xlsx.writeBuffer({ useSharedStrings: false }));
  let xml = strFromU8(files['xl/worksheets/sheet1.xml']);
  const source = /<c r="A1" t="s"><v>\d+<\/v><\/c>/;
  assert.match(xml, source, 'synthetic source string cell');
  const replacements = {
    bare: '<c r="A1"/>',
    str: '<c r="A1" t="str"><v/></c>',
    inline: '<c r="A1" t="inlineStr"><is/></c>',
    absent: '',
  };
  xml = xml.replace(source, replacements[kind]);
  files['xl/worksheets/sheet1.xml'] = strToU8(xml);
  return zipSync(files);
}

function inspect(book, kind, context, expectedLabel, expectedTooltip) {
  const cell = book.getWorksheet('Data').getCell('A1');
  if (kind === 'absent') {
    assert.equal(cell.value, null, `${context} absent value`);
    assert.equal(cell.text, '', `${context} absent text`);
    assert.equal(cell.hyperlink, undefined, `${context} dropped absent source link`);
    return;
  }
  assert.equal(typeof cell.value, 'object', `${context} hyperlink value`);
  assert.equal(cell.value.hyperlink, target, `${context} target`);
  assert.equal(cell.value.tooltip, expectedTooltip, `${context} tooltip`);
  assert.equal(cell.value.text, expectedLabel, `${context} blank label`);
  assert.equal(cell.text, expectedLabel, `${context} cell.text`);
}

let firstReads = 0;
let modelTransfers = 0;
let secondReads = 0;
let absentCases = 0;
for (const kind of [...labels, 'absent']) {
  const bytes = await inputBytes(kind);
  for (const Reader of libraries) {
    const context = `${kind} -> ${Reader === ExcelJS ? 'ExcelJS' : 'ExcelTS'}`;
    if (kind === 'absent' && Reader === ExcelTS) {
      await assert.rejects(new Reader.Workbook().xlsx.load(bytes), { code: 'UNSUPPORTED' });
      absentCases++;
      continue;
    }
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    inspect(
      loaded,
      kind,
      context,
      Reader === ExcelTS ? '' : undefined,
      Reader === ExcelTS ? tooltip : undefined,
    );
    firstReads++;
    if (kind === 'absent') continue;
    if (ExcelTS && Reader === ExcelJS) {
      const transferred = new ExcelTS.Workbook();
      transferred.model = loaded.model;
      inspect(transferred, kind, `${context} model transfer`, '', undefined);
      modelTransfers++;
    }
    for (const useSharedStrings of [true, false]) {
      const saved = await loaded.xlsx.writeBuffer({ useSharedStrings });
      for (const Next of libraries) {
        const again = await new Next.Workbook().xlsx.load(saved);
        const shared = Reader === ExcelTS && useSharedStrings;
        inspect(
          again,
          kind,
          `${context} -> ${Next === ExcelJS ? 'ExcelJS' : 'ExcelTS'} shared=${useSharedStrings}`,
          Next === ExcelTS || shared ? '' : undefined,
          Reader === ExcelTS && Next === ExcelTS ? tooltip : undefined,
        );
        secondReads++;
      }
    }
  }
}
console.log(
  `Verified blank hyperlink labels: ${firstReads} first reads, ${modelTransfers} ExcelJS-to-ExcelTS model transfers, ${secondReads} second reads, ${absentCases} absent-source rejections.`,
);
