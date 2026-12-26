import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelTS from '../lib/index.js';

const { Workbook } = ExcelTS;

// Every line of the sheet has an identity that an edit moves or removes. A reference
// must then cover the same surviving lines as before and those inserted between them.
// This model has its own reader for references and shares no code with the library.
const lastRow = 1048576;
// The part of the sheet in use: the first rows, or the last ones.
const top = { shift: 0, size: 40, low: 40 };
const end = { shift: lastRow - 24, size: 24, low: 14 };

function random(seed) {
  let state = seed;
  const next = () => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return state / 0x80000000;
  };
  return (min, max) => min + Math.floor(next() * (max - min + 1));
}
const letter = (col) => (col > 26 ? 'A' : '') + String.fromCharCode(65 + ((col - 1) % 26));
const number = (text) => [...text].reduce((sum, char) => sum * 26 + char.charCodeAt(0) - 64, 0);

/** The references of a formula as { sheet, rows, cols }. Rows and columns are pairs of
 * lines, or undefined if the reference takes all of them. Null is a lost reference.
 * 'off' has no cell, because it would pass the first or last row. */
function targets(formula, cell, from) {
  return formula.split('+').map((text) => {
    const [, sheet, area] = /^(?:(\w+)!)?(.+)$/.exec(text);
    if (area === '#REF!') return null;
    const ends = area.split(':').map((part) => {
      const [, colMark, col, rowMark, row] = /^(\$?)([A-Z]*)(\$?)(\d*)$/.exec(part);
      // A whole row such as $3 has its mark before the digits.
      const fixedRow = col ? rowMark : colMark || rowMark;
      return {
        col: col && number(col) + (colMark ? 0 : cell.col - from.col),
        row: row && Number(row) + (fixedRow ? 0 : cell.row - from.row),
      };
    });
    const span = (key) => {
      if (ends[0][key] === '') return undefined;
      const lines = ends.map((end) => end[key]);
      return [Math.min(...lines), Math.max(...lines)];
    };
    const rows = span('row');
    if (rows && (rows[0] < 1 || rows[1] > lastRow)) return 'off';
    return { sheet, rows, cols: span('col') };
  });
}

function reference(next, cell, sheets, { shift, low } = top) {
  const sheet = sheets[next(0, sheets.length - 1)];
  const end = (kind) => {
    // Relative references stay on the sheet for all cells of a rule, also for those above
    // its first cell.
    const row =
      shift +
      (next(0, 2) ? Math.min(low, Math.max(6, cell.row - shift + next(-3, 3))) : next(6, low));
    const col = next(0, 2) ? Math.max(1, cell.col + next(-3, 3)) : next(1, 40);
    const mark = () => (next(0, 1) ? '$' : '');
    return (kind === 'row' ? '' : mark() + letter(col)) + (kind === 'column' ? '' : mark() + row);
  };
  const kind = ['cell', 'cell', 'cell', 'row', 'column'][next(0, 4)];
  const range = kind !== 'cell' || next(0, 1);
  return sheet + end(kind) + (range ? ':' + end(kind) : '');
}

const corner = (areas) =>
  areas
    .map(([row, col]) => ({ row, col }))
    .reduce((a, b) => (b.col < a.col || (b.col === a.col && b.row < a.row) ? b : a));
const parse = (ref) =>
  ref.split(' ').map((area) => {
    const [first, last = first] = area.split(':');
    const point = (text) => {
      const [, col, row] = /^([A-Z]+)(\d+)$/.exec(text);
      return [Number(row), number(col)];
    };
    return [...point(first), ...point(last)];
  });

/** The text and origin of each rule for each of its cells. */
function cells(records) {
  const result = new Map();
  for (const { ref, formula } of records) {
    const areas = parse(ref);
    const from = corner(areas);
    for (const [top, left, bottom, right] of areas)
      for (let row = top; row <= bottom; row++)
        for (let col = left; col <= right; col++) {
          const key = row + ',' + col;
          assert.ok(!result.has(key), `two rules for ${key}`);
          result.set(key, targets(formula, { row, col }, from));
        }
  }
  return result;
}

function edit(next, sheet, { shift, size } = top) {
  const axis = next(0, 1) ? 'rows' : 'cols';
  const remove = next(0, 2) ? 0 : next(1, 4);
  const insert = remove && next(0, 2) ? 0 : next(1, 3);
  const base = axis === 'rows' ? shift : 0;
  const start = base + next(1, 16);
  const lines = Array.from({ length: insert }, () => []);
  if (axis === 'rows') sheet.spliceRows(start, remove, ...lines);
  else sheet.spliceColumns(start, remove, ...lines);
  // Replaced lines keep their identity.
  const kept = Math.min(remove, insert);
  const ids = Array.from({ length: base ? size : 120 }, (_, i) => base + i + 1);
  ids.splice(start - base - 1 + kept, remove - kept, ...Array(insert - kept).fill(0));
  // The last lines leave the sheet, or empty ones take their place.
  if (base) while (ids.length !== size) ids.length > size ? ids.pop() : ids.push(0);
  return { axis, base, ids, what: `${axis} ${start} -${remove} +${insert}` };
}

/** What a reference covers after an edit. */
function covered(target, { axis, base, ids }, own) {
  if (!target || target === 'off') return target;
  if (target.sheet ? target.sheet !== 'Data' : !own) return target;
  const lines = target[axis];
  if (!lines) return target;
  const left = ids.flatMap((id, i) => (id >= lines[0] && id <= lines[1] ? [base + i + 1] : []));
  return left.length ? { ...target, [axis]: [left[0], left.at(-1)] } : null;
}

/** Compare every surviving cell, and the inserted cells with the one above or before. */
function compare(before, after, change, own, message) {
  const { axis, base, ids, what } = change;
  const place = (line) => {
    const at = ids.indexOf(line);
    return at < 0 ? undefined : base + at + 1;
  };
  const moved = (target) => covered(target, change, own);
  let count = 0;
  for (const [key, list] of before) {
    const [row, col] = key.split(',').map(Number);
    const at = { row, col };
    if (own) {
      const field = axis === 'rows' ? 'row' : 'col';
      at[field] = place(at[field]);
      if (!at[field]) continue;
    }
    count++;
    const actual = after.get(at.row + ',' + at.col);
    const known = (_, i) => list[i] !== 'off';
    assert.deepEqual(
      actual?.filter(known),
      list.map(moved).filter(known),
      `${message}: ${key} after ${what}`,
    );
  }
  if (!own) return assert.equal(after.size, count, message);
  // An inserted cell is covered if its rule covers both sides of it.
  let inserted = 0;
  for (const key of after.keys()) {
    const line = Number(key.split(',')[axis === 'rows' ? 0 : 1]);
    if (!ids[line - 1 - base]) inserted++;
  }
  assert.equal(after.size, count + inserted, `${message} after ${what}`);
}

const rounds = 200;

function checkRules(place) {
  let split = 0;
  for (let seed = 1; seed <= rounds; seed++) {
    const next = random(seed);
    const workbook = new Workbook();
    workbook.adjustReferences = true;
    const data = workbook.addWorksheet('Data');
    const other = workbook.addWorksheet('Other');
    for (const sheet of [data, other]) {
      const row = place.shift + next(4, 9);
      const col = next(4, 9);
      const areas = [[row, col, row + next(0, 9), col + next(0, 4)]];
      if (next(0, 1))
        areas.push([
          place.shift + next(4, 9),
          col + 6,
          place.shift + next(10, 14),
          col + 6 + next(0, 2),
        ]);
      if (next(0, 1)) areas.reverse();
      const from = corner(areas);
      const formula = Array.from({ length: next(1, 3) }, () =>
        reference(next, from, ['', '', 'Data!', 'Other!'], place),
      ).join('+');
      const ref = areas
        .map(([top, left, bottom, right]) => `${letter(left)}${top}:${letter(right)}${bottom}`)
        .join(' ');
      sheet.addConditionalFormatting({ ref, rules: [{ type: 'expression', formulae: [formula] }] });
      // Each area of a validation is a rule of its own here.
      for (const area of ref.split(' ')) {
        const [first, left] = parse(area)[0];
        const text = reference(next, { row: first, col: left }, ['', 'Data!'], place);
        sheet.dataValidations.add(area, { type: 'custom', formulae: [text] });
      }
    }
    const read = (sheet) => ({
      formats: cells(
        sheet.conditionalFormattings.flatMap(({ ref, rules }) =>
          rules.map((rule) => ({ ref, formula: rule.formulae[0] })),
        ),
      ),
      validations: cells(
        Object.entries(sheet.model.dataValidations ?? {}).map(([ref, rule]) => ({
          ref,
          formula: rule.formulae[0],
        })),
      ),
    });
    for (let step = 0; step < 3; step++) {
      const before = [read(data), read(other)];
      const change = edit(next, data, place);
      const after = [read(data), read(other)];
      split += Number(data.conditionalFormattings.length > 1);
      for (const key of ['formats', 'validations'])
        for (const own of [true, false])
          compare(
            before[Number(!own)][key],
            after[Number(!own)][key],
            change,
            own,
            `${key} ${seed}`,
          );
    }
  }
  // The rounds must contain rules that split.
  assert.ok(split > rounds / 4, String(split));
}
test('each cell of a rule keeps its references through random edits', () => checkRules(top));
test('the same rules hold at the end of the sheet', () => checkRules(end));

test('an inserted cell shares the rule of the cell before it', () => {
  for (let seed = 1; seed <= rounds; seed++) {
    const next = random(seed + 5000);
    const workbook = new Workbook();
    workbook.adjustReferences = true;
    const sheet = workbook.addWorksheet('Data');
    const from = { row: 7, col: 5 };
    const formula = [1, 2].map(() => reference(next, from, [''])).join('+');
    sheet.addConditionalFormatting({
      ref: 'E7:G16',
      rules: [{ type: 'expression', formulae: [formula] }],
    });
    const at = next(8, 16);
    sheet.insertRow(at, []);
    const entry = (row) =>
      sheet.conditionalFormattings.find(({ ref }) =>
        parse(ref).some(([top, , bottom]) => top <= row && row <= bottom),
      );
    assert.ok(entry(at));
    assert.equal(entry(at), entry(at - 1), `${seed}: ${formula} at ${at}`);
  }
});

test('formulas of cells and ranges of names cover the same lines through random edits', () => {
  for (let seed = 1; seed <= rounds; seed++) {
    const next = random(seed + 9000);
    const workbook = new Workbook();
    workbook.adjustReferences = true;
    const data = workbook.addWorksheet('Data');
    const other = workbook.addWorksheet('Other');
    // The first value of a cell is its identity.
    for (const sheet of [data, other])
      for (let i = 0; i < 12; i++) {
        const cell = { row: next(1, 20), col: next(1, 20) };
        const formula = reference(next, cell, ['', 'Data!', 'Other!']);
        sheet.getCell(cell.row, cell.col).value = { formula };
      }
    const row = next(4, 9);
    data.getCell(row, 25).value = {
      formula: reference(next, { row, col: 25 }, ['']),
      shareType: 'shared',
      ref: `Y${row}:Y${row + 6}`,
    };
    for (let i = 1; i <= 6; i++) data.getCell(row + i, 25).value = { sharedFormula: `Y${row}` };
    const [first, left] = [next(1, 12), next(1, 12)];
    const named = `Data!$${letter(left)}$${first}:$${letter(left + next(0, 5))}$${first + next(0, 9)}`;
    workbook.definedNames.add(named, 'area');
    const read = (sheet) => {
      const result = new Map();
      sheet.eachRow((line) =>
        line.eachCell((cell) => {
          if (!cell.formula) return;
          const at = { row: Number(cell.row), col: Number(cell.col) };
          result.set(at.row + ',' + at.col, targets(cell.formula, at, at));
        }),
      );
      return result;
    };
    const names = () => {
      const [range] = workbook.definedNames.getRanges('area').ranges;
      return new Map([
        ['1,1', [range ? targets(range, { row: 1, col: 1 }, { row: 1, col: 1 })[0] : null]],
      ]);
    };
    for (let step = 0; step < 3; step++) {
      const before = [read(data), read(other), names()];
      const change = edit(next, data);
      // The lines that a replacement writes have no formula any more.
      const after = [read(data), read(other), names()];
      const field = change.axis === 'rows' ? 0 : 1;
      const replaced = Number(change.what.split(' ')[1]);
      const [removed, added] = change.what
        .match(/\d+(?!\S)/g)
        .slice(-2)
        .map(Number);
      for (const key of before[0].keys()) {
        const line = Number(key.split(',')[field]);
        if (line >= replaced && line < replaced + Math.min(removed, added)) before[0].delete(key);
      }
      compare(before[0], after[0], change, true, `cells ${seed}`);
      compare(before[1], after[1], change, false, `other cells ${seed}`);
      compare(before[2], after[2], change, false, `name ${seed}`);
    }
  }
});

const origin = { row: 1, col: 1 };
const target = (text) => text && targets(text, origin, origin)[0];

/** The references of a chart, each with its sheet. */
function chartTargets({ options }, sheet) {
  const read = (value) => {
    if (value === undefined) return undefined;
    const found = target(value.ref ?? value);
    return found && { ...found, sheet: found.sheet ?? sheet.name };
  };
  const text = (value) => (typeof value === 'string' ? value : read(value));
  const { title, axes, series } = options;
  return {
    titles: [title, axes?.category?.title, axes?.value?.title].map(text),
    series: series.map(({ name, categories, values }) => [
      read(values),
      text(name),
      read(categories),
    ]),
  };
}
/** A new chart drops what is lost. A loaded one says so. */
function movedChart({ titles, series }, change, loaded) {
  const move = (item) => {
    if (typeof item !== 'object') return item;
    return covered(item, change, false) ?? (loaded ? null : undefined);
  };
  const next = series.map((items) => items.map(move));
  return { titles: titles.map(move), series: loaded ? next : next.filter(([values]) => values) };
}

function randomChart(next) {
  const cells = (single) => {
    const [row, col] = [next(1, 20), next(1, 16)];
    const [down, across] = single ? [0, 0] : next(0, 1) ? [next(0, 6), 0] : [0, next(0, 6)];
    const mark = () => (next(0, 1) ? '$' : '');
    const point = (r, c) => mark() + letter(c) + mark() + r;
    const area = point(row, col) + (single ? '' : ':' + point(row + down, col + across));
    return ['', 'Data!', 'Other!'][next(0, 2)] + area;
  };
  const text = () => [undefined, 'A5', { ref: cells(true) }][next(0, 2)];
  return {
    type: 'line',
    title: text(),
    axes: { category: { title: text() }, value: { title: text() } },
    series: Array.from({ length: next(1, 3) }, () => ({
      name: text(),
      categories: next(0, 1) ? cells(false) : undefined,
      values: cells(false),
    })),
  };
}

test('charts name the same cells through random edits', async () => {
  let gone = 0;
  let shorter = 0;
  for (let seed = 1; seed <= rounds; seed++) {
    const next = random(seed + 13000);
    const workbook = new Workbook();
    for (const name of ['Data', 'Other']) {
      const sheet = workbook.addWorksheet(name);
      sheet.addChart(randomChart(next), 'T1:Z9');
      sheet.addChart(randomChart(next), 'T10:Z19');
    }
    // Some workbooks are loaded, and then the markup must say the same as the chart.
    const loaded = seed % 10 === 0;
    const read = async (book) => new Workbook().xlsx.load(await book.xlsx.writeBuffer());
    const book = loaded ? await read(workbook) : workbook;
    book.adjustReferences = true;
    const charts = book.worksheets.flatMap((sheet) =>
      sheet.getCharts().map((chart) => ({ sheet, chart })),
    );
    for (let step = 0; step < 3; step++) {
      const before = charts.map(({ sheet, chart }) => chartTargets(chart, sheet));
      const listed = charts.map(({ sheet, chart }) => sheet.getCharts().includes(chart));
      const change = edit(next, book.worksheets[0]);
      for (const [i, { sheet, chart }] of charts.entries()) {
        const expected = movedChart(before[i], change, loaded);
        const has = listed[i] && expected.series.length > 0;
        const message = `chart ${seed} ${i} after ${change.what}`;
        assert.equal(sheet.getCharts().includes(chart), has, message);
        if (has) assert.deepEqual(chartTargets(chart, sheet), expected, message);
        gone += Number(listed[i] && !has);
        shorter += Number(has && expected.series.length < before[i].series.length);
      }
    }
    if (!loaded) continue;
    const again = await read(book);
    const said = ({ worksheets }) =>
      worksheets.map((sheet) => sheet.getCharts().map(({ options }) => options));
    assert.deepEqual(said(again), said(book), `file ${seed}`);
  }
  assert.ok(gone > 5 && shorter > 5, `${gone} ${shorter}`);
});

test('pivot tables keep their place and source through random edits', () => {
  let gone = 0;
  for (let seed = 1; seed <= rounds; seed++) {
    const next = random(seed + 17000);
    const workbook = new Workbook();
    workbook.adjustReferences = true;
    const pivots = ['Data', 'Other'].map((name) => {
      const own = name === 'Data';
      // A pivot table cannot lie on its source.
      const [row, col] = [next(1, 14), own ? 20 : next(1, 16)];
      const source = `Data!${letter(col)}${row}:${letter(col + next(1, 5))}${row + next(1, 6)}`;
      const filters = ['a', 'b'].slice(0, next(0, 2));
      const above = filters.length && filters.length + 1;
      const ref = letter(next(1, 14)) + next(4, 16);
      const options = { ref, source, filters, rows: ['c'], values: [{ field: 'd' }] };
      const sheet = workbook.addWorksheet(name);
      return { sheet, own, above, pivot: sheet.addPivotTable(options) };
    });
    for (let step = 0; step < 3; step++) {
      const before = pivots.map(({ pivot }) => ({ ...pivot }));
      const listed = pivots.map(({ sheet, pivot }) => sheet.getPivotTables().includes(pivot));
      const change = edit(next, workbook.worksheets[0]);
      for (const [i, { sheet, own, above, pivot }] of pivots.entries()) {
        const message = `pivot ${seed} ${i} after ${change.what}`;
        const at = target(before[i].ref);
        // The filters, a header and one row, with a name and a value.
        const [first, last] =
          change.axis === 'rows'
            ? [at.rows[0] - above, at.rows[0] + 1]
            : [at.cols[0], at.cols[0] + 1];
        const left = change.ids.find((id) => id >= first && id <= last);
        const has = listed[i] && (!own || left !== undefined);
        assert.equal(sheet.getPivotTables().includes(pivot), has, message);
        gone += Number(listed[i] && !has);
        if (!has) continue;
        const by = own ? change.ids.indexOf(left) + 1 - first : 0;
        const [down, across] = change.axis === 'rows' ? [by, 0] : [0, by];
        assert.equal(pivot.ref, letter(at.cols[0] + across) + (at.rows[0] + down), message);
        const from = target(before[i].source);
        const source = covered(from, change, false);
        const usable = source && source.rows[0] < source.rows[1];
        assert.deepEqual(target(pivot.source), usable ? source : from, message);
      }
    }
  }
  assert.ok(gone > 5, String(gone));
});
