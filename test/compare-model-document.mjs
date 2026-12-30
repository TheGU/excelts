// Compare shared document dates and repeated workbook views across model transfers.
// Usage: node test/compare-model-document.mjs /tmp/excelts-reference [--reference]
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
const libraries = ExcelTS
  ? [
      ['ExcelJS', ExcelJS],
      ['ExcelTS', ExcelTS],
    ]
  : [['ExcelJS', ExcelJS]];

const original = '2022-01-01T08:30:00.000Z';
const editedStamp = '2025-01-01T08:30:00.000Z';
const view = {
  x: 10,
  y: -20,
  width: 12000,
  height: 24000,
  firstSheet: 0,
  activeTab: 0,
  visibility: 'visible',
};

function setup(Library) {
  const book = new Library.Workbook();
  const one = book.addWorksheet('One');
  const two = book.addWorksheet('Two');
  const stamp = new Date(original);
  book.created = stamp;
  book.modified = stamp;
  book.lastPrinted = stamp;
  one.getCell('A1').value = stamp;
  two.getCell('D4').value = { formula: "'One'!A1", result: stamp };
  two.getCell('E4').value = new Date(stamp);
  const repeated = { ...view };
  book.views = [repeated, repeated, { ...view }];
  return book;
}

function read(book) {
  return {
    dates: [
      book.created,
      book.modified,
      book.lastPrinted,
      book.getWorksheet('One').getCell('A1').value,
      book.getWorksheet('Two').getCell('D4').value.result,
    ],
    views: book.views,
  };
}

function check(book, edited, label) {
  const { dates, views } = read(book);
  assert.equal(book.getWorksheet('Two').getCell('E4').value.toISOString(), original, label);
  assert.deepEqual(
    dates.map((date) => date.toISOString()),
    Array(5).fill(edited ? editedStamp : original),
    `${label}: date values`,
  );
  assert.deepEqual(
    views.map(({ activeTab }) => activeTab),
    edited ? [1, 1, 0] : [0, 0, 0],
    `${label}: active tabs`,
  );
}

function checkLinks(book, label) {
  const { dates, views } = read(book);
  for (const date of dates.slice(1)) assert.equal(date, dates[0], label);
  assert.equal(views[0], views[1], label);
  assert.notEqual(views[0], views[2], label);
}

let transfers = 0,
  reads = 0,
  saves = 0,
  migrations = 0;
for (const [name, Library] of libraries) {
  const source = setup(Library);
  checkLinks(source, name + ' live');
  const copy = new Library.Workbook();
  copy.model = structuredClone(source.model);
  checkLinks(copy, name + ' restored');
  copy.created.setUTCFullYear(2025);
  copy.views[0].activeTab = 1;
  check(source, false, name + ' source');
  check(copy, true, name + ' copy');
  transfers++;
  const bytes = await copy.xlsx.writeBuffer();
  for (const [readerName, Reader] of libraries) {
    const loaded = await new Reader.Workbook().xlsx.load(bytes);
    const label = name + ' -> ' + readerName;
    check(loaded, true, label);
    reads++;
    // An ExcelJS model can carry lowercase 'none' from the print settings in ExcelTS files.
    const targets = Reader === ExcelJS ? libraries : [[readerName, Reader]];
    for (const [targetName, Target] of targets) {
      const staged = new Target.Workbook();
      staged.model = structuredClone(loaded.model);
      if (Target !== Reader) {
        migrations++;
        assert.equal(staged.getWorksheet('One').pageSetup.cellComments, 'None');
      }
      check(staged, true, label + ' model -> ' + targetName);
      const next = await staged.xlsx.writeBuffer();
      for (const [nextName, Next] of libraries) {
        const second = await new Next.Workbook().xlsx.load(next);
        check(second, true, label + ' model -> ' + targetName + ' -> ' + nextName);
        saves++;
      }
    }
  }
}
console.log(
  `Verified ${transfers} document model copies, ${reads} XLSX transfers, ${migrations} ExcelJS model imports and ${saves} second saves.`,
);
