// Optional local application check. Requires soffice on PATH and python3 with its uno module.
// LibreOffice makes the same edits as ExcelTS, and both workbooks must then agree.
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Workbook } from '@thegu/excelts';

const png =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==';
const count = Number(process.argv[2] ?? 60);

function random(seed) {
  let state = seed;
  return (min, max) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return min + Math.floor((state / 0x80000000) * (max - min + 1));
  };
}

function build(seed, pictures) {
  const next = random(seed);
  const workbook = new Workbook();
  const names = ['Data', "Bob's list"];
  const sheets = names.map((name) => workbook.addWorksheet(name));
  const mark = () => (next(0, 1) ? '$' : '');
  const letter = (col) => String.fromCharCode(64 + col);
  const cell = () => mark() + letter(next(1, 12)) + mark() + next(1, 30);
  const reference = () => {
    const prefix = ['', 'Data!', "'Bob''s list'!"][next(0, 2)];
    const [a, b] = [next(1, 29), next(1, 11)];
    const kinds = [
      cell,
      cell,
      () =>
        mark() + letter(b) + mark() + a + ':' + mark() + letter(next(b, 12)) + mark() + next(a, 30),
      () => `${mark()}${a}:${mark()}${next(a, 30)}`,
      () => `${mark()}${letter(b)}:${mark()}${letter(next(b, 12))}`,
    ];
    return prefix + kinds[next(0, 4)]();
  };
  const formula = () =>
    [
      () => `SUM(${reference()},${reference()})`,
      () => `COUNT(${reference()})&"A5:B$7"`,
      () => `IF(LOG10(10)=1,ROWS(${reference()}),COLUMNS(${reference()}))`,
      () => `-${cell()}%*Area1+2`,
    ][next(0, 3)]();
  workbook.definedNames.add('Data!$B$8:$D$14', 'Area1');
  for (const sheet of sheets) {
    // Both measure a column of a given width alike, but not one without a width.
    sheet.properties.defaultColWidth = 12;
    for (let row = 1; row <= 20; row++) sheet.getRow(row).height = 15 + (row % 3) * 5;
    for (let col = 1; col <= 14; col++) sheet.getColumn(col).width = 8 + (col % 3) * 4;
    for (let i = 0; i < 25; i++)
      sheet.getCell(next(1, 30), next(1, 12)).value = { formula: formula() };
    sheet.pageSetup.printArea = 'B3:H25';
    sheet.pageSetup.printTitlesRow = '3:4';
    sheet.getRow(next(5, 20)).addPageBreak();
    sheet.addConditionalFormatting({
      ref: `B${next(2, 9)}:D${next(10, 20)}`,
      rules: [{ type: 'expression', formulae: ['TRUE'], style: { font: { bold: true } } }],
    });
    for (const [i, editAs] of pictures ? ['twoCell', 'oneCell', 'absolute'].entries() : []) {
      const id = workbook.addImage({ base64: png, extension: 'png' });
      const [row, col] = [next(2, 12), next(1, 8)];
      const tl = { col: col + 0.5, row: row + next(0, 1) / 2 };
      const br = { col: col + next(1, 3), row: row + next(2, 8) };
      sheet.addImage(id, { tl, br, editAs, altText: `Picture ${i}` });
      if (editAs !== 'oneCell') sheet.addShape({ altText: `Shape ${i}` }, { tl, br, editAs });
    }
    const line = () => {
      const [row, col, length] = [next(1, 25), next(1, 9), next(0, 4)];
      const [down, across] = next(0, 1) ? [length, 0] : [0, length];
      const prefix = ['', 'Data!', "'Bob''s list'!"][next(0, 2)];
      return `${prefix}${letter(col)}${row}:${letter(col + across)}${row + down}`;
    };
    const chart = {
      type: 'column',
      series: Array.from({ length: next(1, 3) }, () => ({
        name: { ref: `'Bob''s list'!${letter(next(1, 12))}${next(1, 30)}` },
        categories: line(),
        values: line(),
      })),
      altText: 'Chart',
    };
    const tl = { col: next(1, 8), row: next(2, 12) };
    const br = { col: tl.col + 3, row: tl.row + 8 };
    const range = { tl, br, editAs: pictures ? 'twoCell' : 'absolute' };
    sheet.addChart(chart, range);
    sheet.addShape({ altText: 'Chart frame' }, range);
  }
  const sales = workbook.addWorksheet('Sales');
  const top = next(2, 6);
  const report = workbook.addWorksheet('Report');
  for (const sheet of [sales, report]) sheet.properties.defaultColWidth = 12;
  const rows = Array.from({ length: next(3, 9) }, (_, i) => ['EWN'[i % 3], 'ab'[i % 2], i + 1]);
  sales.insertRows(top, [['Region', 'Item', 'Amount'], ...rows]);
  report.addPivotTable({
    ref: 'D8',
    source: `Sales!A${top}:C${top + rows.length}`,
    rows: ['Region'],
    filters: next(0, 1) ? ['Item'] : [],
    values: [{ field: 'Amount' }],
  });
  return { workbook, next };
}

// LibreOffice keeps the size of a picture whose last line is deleted, and removes one whose
// lines are all deleted. ExcelTS keeps a picture and moves its corners to the next line.
const cutsObject = (sheet, rows, at, lines) =>
  [sheet.getImages(), sheet.getCharts(), sheet.getShapes()].flat().some(({ range }) => {
    const { tl, br, editAs } = range;
    if (editAs === 'absolute') return false;
    const corners = rows ? [tl.nativeRow, br.nativeRow] : [tl.nativeCol, br.nativeCol];
    return [corners[0] + 1, corners[1], corners[1] + 1].some(
      (line) => line >= at && line < at + lines,
    );
  });

const spans = (text, rows) => {
  const [, sheet, area] = /^(?:(.+)!)?(.+)$/.exec(text);
  const lines = area.split(':').map((point) => {
    const [, col, row] = /^([A-Z]+)(\d+)$/.exec(point);
    return rows ? Number(row) : col.charCodeAt(0) - 64;
  });
  return { sheet: sheet?.replace(/^'(.*)'$/, '$1').replaceAll("''", "'"), lines };
};
// LibreOffice keeps the former cells of a series when all of them are deleted. ExcelTS leaves
// the series out.
const emptiesChart = ({ workbook, name }, rows, at, lines) =>
  workbook.worksheets.some((own) =>
    own.getCharts().some(({ options }) =>
      options.series
        .flatMap((series) => [series.name.ref, series.categories, series.values])
        .map((text) => spans(text, rows))
        .some(
          ({ sheet = own.name, lines: [first, last = first] }) =>
            sheet === name && first >= at && last < at + lines,
        ),
    ),
  );

// LibreOffice refuses an edit inside a pivot table. The source needs its columns, its header
// row and a data row.
function breaksPivot(sheet, rows, insert, at, lines) {
  const { workbook, name } = sheet;
  const [pivot] = workbook.getWorksheet('Report').getPivotTables();
  const after = at + (insert ? 0 : lines);
  if (name === 'Report') {
    const {
      lines: [first],
    } = spans(pivot.ref, rows);
    return after > first - (rows && pivot.filters.length ? 2 : 0);
  }
  const {
    lines: [first, last],
  } = spans(pivot.source, rows);
  if (name !== 'Sales' || after <= first || at > last) return false;
  return !rows || (!insert && (at <= first || (at === first + 1 && after > last)));
}

// A line inserted below or behind a conditional format takes its rules in LibreOffice.
const extendsFormat = (sheet, rows, at) =>
  sheet.conditionalFormattings.some(({ ref }) => {
    const [, col, row] = /:([A-Z]+)(\d+)$/.exec(ref);
    return at === (rows ? Number(row) : sheet.getColumn(col).number) + 1;
  });

const work = await mkdtemp(join(tmpdir(), 'excelts-references-'));
try {
  const cases = [];
  for (let seed = 1; seed <= count; seed++) {
    // Every second workbook has pictures and shapes, and its edits leave their corners in place.
    const { workbook, next } = build(seed, seed % 2 === 0);
    const before = join(work, `${seed}-before.xlsx`);
    const after = join(work, `${seed}-after.xlsx`);
    await workbook.xlsx.writeFile(before);
    workbook.adjustReferences = true;
    const edits = [];
    // An insertion in LibreOffice gives a deleted reference a cell again.
    let deleted = false;
    for (let i = 0; i < 5; i++) {
      const [sheet, rows, insert] = [next(0, 3), next(0, 2) > 0, !deleted && next(0, 1) > 0];
      const [at, lines] = [next(1, rows ? 28 : 10), next(1, rows ? 6 : 3)];
      const target = workbook.worksheets[sheet];
      if (insert ? extendsFormat(target, rows, at) : cutsObject(target, rows, at, lines)) continue;
      if (!insert && emptiesChart(target, rows, at, lines)) continue;
      if (breaksPivot(target, rows, insert, at, lines)) continue;
      deleted ||= !insert;
      const blank = Array.from({ length: insert ? lines : 0 }, () => []);
      if (rows) target.spliceRows(at, insert ? 0 : lines, ...blank);
      else target.spliceColumns(at, insert ? 0 : lines, ...blank);
      const heights = rows ? blank.map((_, line) => target.getRow(at + line).height ?? null) : [];
      edits.push([
        sheet,
        rows ? 'row' : 'column',
        insert ? 'insert' : 'delete',
        at,
        lines,
        heights,
      ]);
    }
    await workbook.xlsx.writeFile(after);
    cases.push({ before, after, edits });
  }
  const list = join(work, 'cases.json');
  await writeFile(list, JSON.stringify(cases));
  const script = fileURLToPath(new URL('./reference-moves.py', import.meta.url));
  const output = execFileSync('python3', [script, list, join(work, 'profile')], {
    env: { ...process.env, LC_ALL: 'C.UTF-8', XDG_CACHE_HOME: work },
    timeout: 1_200_000,
    encoding: 'utf8',
  });
  assert.match(output, new RegExp(`${count} workbooks agree`));
  console.log(output.trim());
} finally {
  await rm(work, { recursive: true, force: true });
}
