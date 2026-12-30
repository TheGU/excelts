import test from 'node:test';
import assert from 'node:assert/strict';
import { strFromU8, unzipSync } from 'fflate';
import { Workbook, stream } from '@thegu/excelts';

const fields = ['font', 'fill', 'border', 'alignment', 'protection', 'numFmt'];
const solid = (argb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
const next = {
  font: { name: 'Arial', size: 15, bold: true },
  fill: solid('FF00FF00'),
  border: { bottom: { style: 'double' } },
  alignment: { vertical: 'top' },
  protection: { locked: false, hidden: true },
  numFmt: '0.0%',
};
const base = {
  font: { name: 'Arial', size: 9 },
  fill: solid('FFFF0000'),
  border: { left: { style: 'thin' } },
  alignment: { horizontal: 'center' },
  protection: { locked: false, hidden: false },
  numFmt: '0.00',
};
const reload = async (sheet) =>
  (await new Workbook().xlsx.load(await sheet.workbook.xlsx.writeBuffer())).worksheets[0];
const read = (target) => Object.fromEntries(fields.map((key) => [key, target[key]]));

/** A loaded grid of values whose cells and columns all have one format. */
async function loadedGrid(rows = 4, cols = 3, prepare = () => {}) {
  const sheet = new Workbook().addWorksheet('S');
  for (let col = 1; col <= cols; col++) sheet.getColumn(col).style = structuredClone(base);
  for (let row = 1; row <= rows; row++)
    for (let col = 1; col <= cols; col++) {
      sheet.getCell(row, col).value = row * 10 + col;
      sheet.getCell(row, col).style = structuredClone(base);
    }
  prepare(sheet);
  return reload(sheet);
}
/** Every cell, by address, with a field that differs from the common format. */
function changed(sheet, key, value = next[key]) {
  const result = [];
  sheet.eachRow((row) =>
    row.eachCell((cell) => {
      const actual = read(cell);
      const own = actual[key];
      try {
        assert.deepEqual(own, base[key]);
      } catch {
        assert.deepEqual(own, value);
        result.push(cell.address);
      }
      assert.deepEqual({ ...actual, [key]: base[key] }, base);
    }),
  );
  return result.join(' ');
}
const formats = async (sheet) => {
  const files = unzipSync(await sheet.workbook.xlsx.writeBuffer());
  return Number(/<cellXfs count="(\d+)"/.exec(strFromU8(files['xl/styles.xml']))[1]);
};

test('a field set on one loaded cell leaves the cells with the same format alone', async () => {
  for (const key of fields) {
    const sheet = await loadedGrid();
    assert.equal(sheet.getCell('A1').style, sheet.getCell('C4').style);
    sheet.getCell('B2')[key] = next[key];
    assert.equal(changed(sheet, key), 'B2');
    assert.deepEqual(read(sheet.getColumn(2)), base);
    assert.equal(await formats(sheet), 3);
    assert.equal(changed(await reload(sheet), key), 'B2');
    sheet.getCell('B2')[key] = undefined;
    assert.equal(sheet.getCell('B2')[key], undefined);
    assert.deepEqual(read(sheet.getCell('B3')), base);
  }
});

test('a field set on one loaded row changes that row alone', async () => {
  for (const key of fields) {
    const sheet = await loadedGrid();
    sheet.getRow(2)[key] = next[key];
    assert.equal(changed(sheet, key), 'A2 B2 C2');
    assert.deepEqual(sheet.getRow(2)[key], next[key]);
    assert.deepEqual(read(sheet.getColumn(2)), base);
    assert.equal(await formats(sheet), 4);
    // The cells of the row had one style object and still do.
    assert.equal(sheet.getCell('A2').style, sheet.getCell('C2').style);
  }
});

test('a field set on one loaded column changes that column alone', async () => {
  for (const key of fields) {
    const sheet = await loadedGrid();
    sheet.getColumn(2)[key] = next[key];
    assert.equal(changed(sheet, key), 'B1 B2 B3 B4');
    assert.deepEqual(read(sheet.getColumn(2)), { ...base, [key]: next[key] });
    assert.deepEqual(read(sheet.getColumn(1)), base);
    assert.equal(await formats(sheet), 3);
    // The column and its cells had one style object and still do.
    assert.equal(sheet.getCell('B4').style, sheet.getColumn(2).style);
    sheet.getColumn(2).style[key] = base[key];
    assert.equal(changed(sheet, key), '');
  }
});

test('editing a shared style object or a component still reaches every loaded cell', async () => {
  const sheet = await loadedGrid();
  sheet.getCell('B2').numFmt = '0%';
  sheet.getCell('A1').style.numFmt = '0.0';
  assert.equal(sheet.getCell('C4').numFmt, '0.0');
  assert.equal(sheet.getCell('B2').numFmt, '0%');
  // The detached cell keeps the other components of the format it left.
  for (const key of ['font', 'fill', 'border', 'alignment', 'protection'])
    assert.equal(sheet.getCell('B2')[key], sheet.getCell('A1')[key], key);
  sheet.getCell('A1').font.size = 21;
  sheet.getCell('B2').alignment.wrapText = true;
  sheet.getCell('B2').protection.hidden = true;
  for (const address of ['A1', 'B2', 'C4']) {
    assert.equal(sheet.getCell(address).font.size, 21);
    assert.equal(sheet.getCell(address).alignment.wrapText, true);
    assert.equal(sheet.getCell(address).protection.hidden, true);
  }
  const saved = await reload(sheet);
  for (const address of ['A1', 'B2', 'C4']) {
    assert.equal(saved.getCell(address).font.size, 21);
    assert.equal(saved.getCell(address).alignment.wrapText, true);
    assert.equal(saved.getCell(address).protection.hidden, true);
  }
});

test('a component read before a setter stays with the cell', async () => {
  const sheet = await loadedGrid();
  const { fill, alignment } = sheet.getCell('A1');
  sheet.getCell('A1').font = next.font;
  assert.equal(sheet.getCell('A1').font, next.font);
  assert.equal(sheet.getCell('A1').fill, fill);
  assert.equal(sheet.getCell('A1').alignment, alignment);
  assert.equal(sheet.getCell('A2').fill, fill);
});

test('a rejected field leaves a loaded cell, row or column on its format', async () => {
  const sheet = await loadedGrid();
  const { style } = sheet.getCell('A1');
  for (const target of [sheet.getCell('A1'), sheet.getRow(1), sheet.getColumn(1)])
    assert.throws(() => (target.font = { size: -1 }), RangeError);
  assert.equal(sheet.getCell('A1').style, style);
  assert.equal(changed(sheet, 'font'), '');
});

test('cells given one style object keep it until a setter changes one of them', () => {
  for (const attach of ['object', 'style of a cell']) {
    const sheet = new Workbook().addWorksheet('S');
    const own = structuredClone(base);
    sheet.getCell('A1').style = own;
    const shared = attach === 'object' ? own : sheet.getCell('D1').style;
    if (attach !== 'object') {
      for (const key of fields) sheet.getCell('D1')[key] = own[key];
      sheet.getCell('A1').style = shared;
    }
    sheet.getCell('B1').style = shared;
    sheet.getRow(5).style = shared;
    sheet.getColumn(5).style = shared;
    shared.numFmt = '0.0';
    for (const target of [sheet.getCell('A1'), sheet.getRow(5), sheet.getColumn(5)])
      assert.equal(target.numFmt, '0.0');
    sheet.getCell('A1').numFmt = '0%';
    sheet.getRow(5).font = next.font;
    sheet.getColumn(5).fill = next.fill;
    assert.deepEqual(read(shared), { ...base, numFmt: '0.0' });
    assert.equal(sheet.getCell('B1').style, shared);
    assert.deepEqual(read(sheet.getCell('A1')), { ...base, numFmt: '0%' });
    assert.deepEqual(read(sheet.getRow(5)), { ...base, numFmt: '0.0', font: next.font });
    assert.deepEqual(read(sheet.getColumn(5)), { ...base, numFmt: '0.0', fill: next.fill });
    assert.equal(sheet.getCell('A1').font, shared.font);
  }
});

test('copying the style of a loaded cell does not connect the setters of the copy', async () => {
  const sheet = await loadedGrid();
  const target = sheet.getCell('E9');
  target.style = sheet.getCell('A1').style;
  target.font = next.font;
  assert.equal(changed(sheet, 'font'), '');
  assert.deepEqual(read(target), { ...base, font: next.font });
});

test('a style derived from the style of a loaded cell, row or column is a new style', async () => {
  for (const derive of [Object.create, (style) => ({ ...style })]) {
    for (const [name, expected] of [
      ['A2', 'A2'],
      ['row', 'none'],
      ['column', 'none'],
    ]) {
      const sheet = await loadedGrid();
      const target =
        name === 'row'
          ? sheet.getRow(2)
          : name === 'column'
            ? sheet.getColumn(1)
            : sheet.getCell(name);
      target.style = structuredClone(base);
      if (name === 'A2') target.style = sheet.getCell('B2').style;
      const source = target.style;
      target.style = derive(target.style);
      assert.notEqual(target.style, source);
      target.style.fill = next.fill;
      target.style.numFmt = '0%';
      const own = { ...base, fill: next.fill, numFmt: '0%' };
      assert.deepEqual(read(target), own);
      assert.deepEqual(read(source), base);
      if (expected === 'A2') sheet.getCell('A2').numFmt = base.numFmt;
      assert.equal(changed(sheet, 'fill') || 'none', expected);
      const saved = await reload(sheet);
      assert.equal(changed(saved, 'fill') || 'none', expected);
      const copy = expected === 'A2' ? saved.getCell('A2') : undefined;
      if (copy) assert.deepEqual(copy.fill, next.fill);
      if (name === 'column') assert.deepEqual(read(saved.getColumn(1)), own);
      if (name === 'row') assert.deepEqual(read(saved.getRow(2)), own);
      // The new style can be shared and set like any other.
      const other = sheet.getCell('F9');
      other.style = target.style;
      other.font = next.font;
      assert.deepEqual(target.font, base.font);
    }
  }
});

test('a derived style reads its source, but not the setters of the cells that keep it', async () => {
  const sheet = await loadedGrid(1, 2);
  sheet.getColumn(1).style = {};
  sheet.getColumn(2).style = {};
  sheet.getCell('A1').style = Object.create(sheet.getCell('A1').style);
  sheet.getCell('B1').style.numFmt = '0.0';
  assert.equal(sheet.getCell('A1').numFmt, '0.0');
  sheet.getCell('B1').font = next.font;
  assert.deepEqual(sheet.getCell('A1').font, base.font);
  sheet.getCell('A1').numFmt = '0%';
  assert.equal(sheet.getCell('B1').numFmt, '0.0');
  const last = sheet.getCell('C1');
  last.style = Object.create(sheet.getCell('A1').style);
  sheet.getCell('A1').fill = next.fill;
  assert.deepEqual(last.fill, base.fill);
  sheet.getCell('A1').fill = base.fill;
  const saved = await reload(sheet);
  assert.equal(saved.getCell('A1').numFmt, '0%');
  assert.deepEqual(saved.getCell('A1').fill, base.fill);
});

test('a write through a proxy of a style still reaches the cell', () => {
  const cell = new Workbook().addWorksheet('S').getCell('A1');
  cell.font = base.font;
  new Proxy(cell.style, {}).font = next.font;
  new Proxy(cell.style, {}).fill = next.fill;
  assert.equal(cell.font, next.font);
  assert.equal(cell.fill, next.fill);
  const other = cell.worksheet.getCell('A2');
  other.style = new Proxy(cell.style, {
    get: (style, key) => (key === 'numFmt' ? '0%' : Reflect.get(style, key)),
  });
  assert.equal(other.numFmt, '0%');
  assert.equal(cell.numFmt, undefined);
  cell.font = base.font;
  assert.deepEqual(other.font, next.font);
});

test('a falsy style or number format means no format', async () => {
  for (const nothing of [false, null, undefined, '', 0]) {
    const sheet = await loadedGrid(2, 2);
    const targets = [sheet.getCell('B2'), sheet.getRow(1), sheet.getColumn(2)];
    for (const target of targets) {
      target.style = structuredClone(base);
      target.numFmt = nothing;
      assert.ok(!target.numFmt);
      assert.deepEqual(target.font, base.font);
      target.style = nothing;
      assert.deepEqual(read(target), read({}));
    }
    const saved = await reload(sheet);
    assert.deepEqual(read(saved.getCell('B2')), read({}));
    assert.deepEqual(read(saved.getRow(1)), read({}));
    assert.deepEqual(read(saved.getColumn(2)), read({}));
    assert.deepEqual(read(saved.getCell('A2')), base);
  }
  const cell = new Workbook().addWorksheet('S').getCell('A1');
  for (const invalid of ['bold', 5, true, []])
    assert.throws(() => (cell.style = invalid), TypeError);
});

test('a style that nothing else uses stays the style of its cell, row or column', async () => {
  const sheet = new Workbook().addWorksheet('S');
  for (const target of [sheet.getCell('A1'), sheet.getRow(3), sheet.getColumn(3)]) {
    const own = structuredClone(base);
    target.style = own;
    target.font = next.font;
    assert.equal(target.style, own);
    assert.equal(own.font, next.font);
  }
  sheet.getCell('B1').font = base.font;
  const { style } = sheet.getCell('B1');
  sheet.getCell('B1').numFmt = '0%';
  assert.equal(sheet.getCell('B1').style, style);
  assert.equal(style.numFmt, '0%');

  // A definition keeps the supplied object, and so do its header cells.
  const given = structuredClone(base);
  sheet.getColumn(4).defn = { header: 'H', style: given };
  sheet.getColumn(4).numFmt = '0%';
  assert.equal(sheet.getColumn(4).style, given);
  assert.equal(given.numFmt, '0%');

  // All cells with this format are in the row, so their object can change.
  const loaded = await loadedGrid(1);
  const before = loaded.getCell('A1').style;
  loaded.getCell('B1').style = {};
  loaded.getColumn(1).style = {};
  loaded.getColumn(2).style = {};
  loaded.getColumn(3).style = {};
  loaded.getRow(1).font = next.font;
  assert.equal(loaded.getCell('A1').style, before);
  assert.equal(before.font, next.font);
});

test('cells of a merge keep sharing their style through a setter', async () => {
  const merged = ['A2', 'B2', 'A3', 'B3'];
  for (const key of fields) {
    for (const loaded of [true, false]) {
      const sheet = await loadedGrid(4, 3, (s) => loaded && s.mergeCells('A2:B3'));
      if (!loaded) sheet.mergeCells('A2:B3');
      for (const address of merged) {
        sheet.getCell(address)[key] = next[key];
        assert.equal(changed(sheet, key), merged.join(' '), `${key} ${address} ${loaded}`);
        sheet.getCell(address)[key] = base[key];
        assert.equal(changed(sheet, key), '');
      }
      sheet.getRow(3)[key] = next[key];
      assert.equal(changed(sheet, key), 'A2 B2 A3 B3 C3');
      sheet.getColumn(2)[key] = next[key];
      assert.equal(changed(sheet, key), 'B1 A2 B2 A3 B3 C3 B4');
    }
  }
});

test('a merge leaves a shared style together with followers that were never read', async () => {
  const sheet = await loadedGrid(2);
  sheet.mergeCells('A1:A9');
  sheet.getRow(8).font = next.font;
  assert.equal(changed(sheet, 'font').split(' ').length, 9);
  assert.deepEqual(sheet.getCell('B1').font, base.font);
  sheet.getColumn(1).numFmt = '0%';
  assert.equal(sheet.getCell('A9').numFmt, '0%');
  assert.equal(sheet.getCell('B2').numFmt, '0.00');
  // One replaced follower no longer takes part.
  sheet.getCell('A5').style = structuredClone(base);
  sheet.getCell('A1').font = { size: 30 };
  assert.equal(sheet.getCell('A6').font.size, 30);
  assert.equal(sheet.getCell('A5').font.size, 9);
  sheet.unMergeCells('A1');
  sheet.getCell('A1').font = { size: 31 };
  assert.equal(sheet.getCell('A5').font.size, 9);
});

test('direct links share a setter with their master alone', async () => {
  const sheet = await loadedGrid();
  sheet.getCell('B1').merge(sheet.getCell('A1'));
  sheet.getCell('C1').merge(sheet.getCell('A1'), true);
  sheet.getCell('B1').font = next.font;
  assert.equal(changed(sheet, 'font'), 'A1 B1 C1');
  sheet.getCell('B1').unmerge();
  sheet.getCell('B1').font = base.font;
  assert.equal(changed(sheet, 'font'), 'A1 C1');
});

test('a duplicated or moved row keeps its format when a setter changes its source', async () => {
  for (const insert of [false, true]) {
    const sheet = await loadedGrid(3);
    sheet.getRow(1).style = structuredClone(base);
    sheet.duplicateRow(1, 2, insert);
    assert.equal(sheet.getRow(2).style, sheet.getRow(1).style);
    assert.equal(sheet.getCell('A2').style, sheet.getCell('A1').style);
    sheet.getCell('A1').font = next.font;
    assert.equal(changed(sheet, 'font'), 'A1');
    sheet.getRow(2).font = next.font;
    assert.equal(changed(sheet, 'font'), 'A1 A2 B2 C2');
    assert.deepEqual(sheet.getRow(1).font, base.font);
    assert.deepEqual(sheet.getRow(3).font, base.font);
  }
  const sheet = await loadedGrid(3);
  sheet.insertRow(2, [1, 2, 3], 'i');
  sheet.spliceRows(1, 1);
  sheet.spliceColumns(1, 0, [7, 8]);
  sheet.getCell('B1').font = next.font;
  sheet.getCell('C3').font = next.font;
  sheet.getColumn(4).font = next.font;
  assert.deepEqual(
    [1, 2, 3].map((n) => [2, 3, 4].map((c) => sheet.getCell(n, c).font.bold ?? false)),
    [
      [true, false, true],
      [false, false, true],
      [false, true, true],
    ],
  );
});

test('a handle from before a splice changes its moved cell or fails', async () => {
  const sheet = new Workbook().addWorksheet('S');
  const cell = sheet.getCell('A1');
  cell.font = base.font;
  sheet.insertRow(1, []);
  cell.font = next.font;
  assert.equal(sheet.getCell('A2').font, next.font);

  const loaded = await loadedGrid(2, 1);
  const former = loaded.getCell('A1');
  loaded.insertRow(1, []);
  assert.throws(() => (former.font = next.font), /Detached cell/);
  // The moved cell leaves the format, so a write could only reach the others.
  loaded.getCell('A2').font = { size: 20 };
  loaded.getColumn(1).style = {};
  assert.throws(() => (former.font = next.font), /Detached cell/);
  assert.equal(loaded.getCell('A3').font.size, 9);
});

test('a table column formats its own cells alone', async () => {
  const sheet = await loadedGrid();
  sheet.addTable({
    name: 'T',
    ref: 'A2',
    columns: [{ name: 'a', style: { font: next.font } }, { name: 'b' }],
    rows: [[1, 2]],
  });
  assert.equal(changed(sheet, 'font'), 'A2 A3');
});

test('a copied model keeps shared styles apart from setters', async () => {
  const source = await loadedGrid(4, 3, (s) => s.mergeCells('A1:B1'));
  source.mergeCells('A3:B3');
  source.getCell('B1');
  const book = new Workbook();
  book.model = structuredClone(source.workbook.model);
  const [sheet] = book.worksheets;
  assert.equal(sheet.getCell('A2').style, sheet.getCell('C4').style);
  sheet.getCell('A2').font = next.font;
  assert.equal(changed(sheet, 'font'), 'A2');
  sheet.getCell('B1').font = next.font;
  sheet.getCell('A3').font = next.font;
  assert.equal(changed(sheet, 'font'), 'A1 B1 A2 A3 B3');
  assert.equal(changed(source, 'font'), '');
  // A cell keeps its connection to the components it did not replace.
  const again = new Workbook();
  again.model = structuredClone(book.model);
  again.worksheets[0].getCell('A2').alignment.wrapText = true;
  assert.equal(again.worksheets[0].getCell('C4').alignment.wrapText, true);
});

test('a retained locale format leaves only the cell with a new number format', async () => {
  const sheet = new Workbook().addWorksheet('S');
  sheet.getCell('A1').value = 1;
  sheet.getCell('A2').value = 2;
  sheet.getCell('A3').value = 3;
  const book = new Workbook();
  const model = structuredClone(sheet.workbook.model);
  const style = { numFmtId: 41, font: { size: 9 } };
  for (const row of model.worksheets[0].rows) row.cells[0].style = style;
  book.model = model;
  const loaded = await reload(book.worksheets[0]);
  loaded.getCell('A1').numFmt = '0.00';
  loaded.getCell('A2').font = { size: 20 };
  const files = unzipSync(await loaded.workbook.xlsx.writeBuffer());
  const xfs = strFromU8(files['xl/styles.xml'])
    .match(/<cellXfs.*<\/cellXfs>/s)[0]
    .match(/numFmtId="\d+"/g);
  const cells = strFromU8(files['xl/worksheets/sheet1.xml']).match(/ s="\d+"/g);
  assert.deepEqual(
    cells.map((s) => xfs[Number(/\d+/.exec(s)[0])]),
    ['numFmtId="2"', 'numFmtId="41"', 'numFmtId="41"'],
  );
});

test('streamed rows match the document writer after setters on a shared style', async () => {
  const fill = (sheet, done = () => {}) => {
    const shared = structuredClone(base);
    for (let n = 1; n <= 6; n++) {
      const row = sheet.addRow([1, 2, 3]);
      row.eachCell((cell) => (cell.style = shared));
      if (n % 2) row.getCell(2).numFmt = '0%';
      if (n % 3 === 0) row.font = next.font;
      done(row);
    }
  };
  const book = new Workbook();
  fill(book.addWorksheet('S'));
  const writer = new stream.xlsx.WorkbookWriter({ useStyles: true });
  fill(writer.addWorksheet('S'), (row) => row.commit());
  await writer.commit();
  const buffered = await reload(book.worksheets[0]);
  const streamed = (await new Workbook().xlsx.load(writer.stream.read())).worksheets[0];
  for (let row = 1; row <= 6; row++)
    for (let col = 1; col <= 3; col++) {
      const expected = {
        ...base,
        ...(row % 2 && col === 2 && { numFmt: '0%' }),
        ...(row % 3 === 0 && { font: next.font }),
      };
      assert.deepEqual(read(buffered.getCell(row, col)), expected);
      assert.deepEqual(read(streamed.getCell(row, col)), expected);
    }
});

// Compare random edits with a model in which every cell owns a plain record.
// Cells of one merge point to the same record.
test('random setters match a model without shared styles', async () => {
  const choices = {
    font: [next.font, base.font, { name: 'Arial', size: 20, italic: true }, undefined],
    fill: [next.fill, base.fill],
    border: [next.border, base.border],
    alignment: [next.alignment, base.alignment, undefined],
    protection: [next.protection, base.protection],
    numFmt: ['0%', '0.00', '0.000'],
  };
  const omitted = {
    font: { name: 'Calibri', size: 11 },
    fill: { type: 'pattern', pattern: 'none' },
    border: {},
  };
  const size = 6;
  const width = 4;
  for (let seed = 1; seed <= 60; seed++) {
    let state = seed * 2654435761;
    const random = (n) => {
      state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
      return Math.floor((state / 2 ** 32) * n);
    };
    const pick = (list) => list[random(list.length)];
    let sheet = new Workbook().addWorksheet('S');
    let grid = [];
    // An unformatted follower would inherit from its row on import.
    let columns = Array.from({ length: width }, () => ({ numFmt: '0.00' }));
    for (let c = 1; c <= width; c++) sheet.getColumn(c).numFmt = '0.00';
    let merges = [];
    const record = () => Object.fromEntries(fields.map((key) => [key, pick(choices[key])]));
    for (let r = 0; r < size; r++) {
      grid.push([]);
      for (let c = 0; c < width; c++) {
        sheet.getCell(r + 1, c + 1).value = r * 10 + c;
        grid[r].push({ numFmt: '0.00' });
      }
    }
    const at = (r, c) => sheet.getCell(r + 1, c + 1);
    const steps = [];
    const edits = {
      cell(r, c, key, value) {
        at(r, c)[key] = value;
        grid[r][c][key] = value;
      },
      row(r, _c, key, value) {
        sheet.getRow(r + 1)[key] = value;
        for (const cell of new Set(grid[r])) cell[key] = value;
      },
      column(_r, c, key, value) {
        sheet.getColumn(c + 1)[key] = value;
        columns[c][key] = value;
        for (const row of grid) row[c][key] = value;
      },
      replace(r, c) {
        const style = record();
        at(r, c).style = style;
        grid[r][c] = { ...style };
      },
      share(r, c) {
        const from = random(size);
        if (from === r) return;
        at(r, c).style = at(from, c).style;
        grid[r][c] = { ...grid[from][c] };
      },
      duplicate(r) {
        if (merges.length || r + 1 >= size) return;
        sheet.duplicateRow(r + 1, 1, false);
        grid[r + 1] = grid[r].map((cell) => ({ ...cell }));
      },
      move(r) {
        if (merges.length) return;
        sheet.spliceRows(r + 1, 1);
        sheet.insertRow(1, [1, 2, 3, 4]);
        grid.splice(r, 1);
        grid.unshift(columns.map((column) => ({ ...column })));
      },
      merge(r, c) {
        if (r + 1 >= size || c + 1 >= width) return;
        const cells = [
          [r, c],
          [r, c + 1],
          [r + 1, c],
          [r + 1, c + 1],
        ];
        if (merges.some((m) => m.some(([y, x]) => cells.some(([i, j]) => i === y && j === x))))
          return;
        sheet.mergeCells(r + 1, c + 1, r + 2, c + 2);
        merges.push(cells);
        for (const [y, x] of cells) grid[y][x] = grid[r][c];
      },
      async reload() {
        const distinct = new Set(
          [...grid.flat(), ...columns].map((cell) =>
            JSON.stringify(fields.map((key) => cell[key] ?? null)),
          ),
        );
        distinct.add(JSON.stringify(fields.map(() => null)));
        // A row format can add at most one record per row.
        assert.ok((await formats(sheet)) <= distinct.size + size);
        sheet = await reload(sheet);
        const known = merges.map(() => new Map());
        // A loaded format also reports the components that it left out.
        const loaded = (cell) => {
          const set = Object.entries(cell).filter(([, value]) => value !== undefined);
          return set.length ? { ...omitted, ...Object.fromEntries(set) } : {};
        };
        grid = grid.map((row, r) =>
          row.map((cell, c) => {
            const m = merges.findIndex((cells) => cells.some(([y, x]) => y === r && x === c));
            const text = JSON.stringify(fields.map((key) => cell[key] ?? null));
            // Cells of a loaded merge share the format that they have in common.
            if (m < 0 || /^\[(null,?)+\]$/.test(text)) return loaded(cell);
            if (!known[m].has(text)) known[m].set(text, loaded(cell));
            return known[m].get(text);
          }),
        );
        columns = columns.map(loaded);
      },
    };
    const names = ['cell', 'cell', 'cell', 'row', 'column', ...Object.keys(edits).slice(3)];
    for (let step = 0; step < 25; step++) {
      const name = pick(names);
      const key = pick(fields);
      const [r, c, value] = [random(size), random(width), pick(choices[key])];
      steps.push(`${name}(${r},${c},${key})`);
      await edits[name](r, c, key, value);
      for (let y = 0; y < size; y++)
        for (let x = 0; x < width; x++)
          for (const field of fields)
            assert.deepEqual(
              at(y, x)[field],
              grid[y][x][field],
              `seed ${seed}: ${field} of ${at(y, x).address} after ${steps.join(' ')}`,
            );
    }
  }
});
