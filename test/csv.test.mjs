import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';
import { Readable, Writable } from 'node:stream';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const decode = (bytes) => new TextDecoder().decode(bytes);
const chunks = async function* (text) {
  for (const b of new TextEncoder().encode(text)) yield Uint8Array.of(b);
};

test('CSV handles split UTF-8, quoted CRLF, quotes, delimited and typed fields', async () => {
  const book = new Workbook();
  const sheet = await book.csv.read(
    chunks(
      '\ufeffname,note,count,flag,err\r\n李,"line 1\r\nline ""2""",002,false,#N/A\r\n\r\n=1+1,,0,true,\r\n',
    ),
    { sheetName: 'CSV' },
  );
  assert.equal(book.getWorksheet('CSV'), sheet);
  assert.deepEqual(sheet.getRow(2).values, [
    ,
    '李',
    'line 1\r\nline "2"',
    2,
    false,
    { error: '#N/A' },
  ]);
  assert.equal(sheet.rowCount, 4);
  assert.equal(sheet.getCell('A4').value, '=1+1');
  assert.equal(sheet.getCell('C4').value, 0);
  assert.equal(sheet.getCell('D4').value, true);
  assert.equal(sheet.getCell('B4').value, null);
});
test('CSV errors and budgets leave workbook tabs unchanged', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Original');
  for (const [text, options] of [
    ['"unterminated', {}],
    ['"done"junk', {}],
    ['a,b', { maxCells: 1 }],
    ['abc', { maxInputBytes: 2 }],
    ['1', { signal: AbortSignal.abort() }],
    [
      '1',
      {
        map: () => {
          throw new Error('mapping failed');
        },
      },
    ],
  ]) {
    await assert.rejects(book.csv.read(chunks(text), options));
    assert.deepEqual(book.worksheets, [original]);
  }
  await assert.rejects(book.csv.read(Readable.from([Buffer.from([0xff])])));
  assert.throws(() => book.csv.createInputStream(), /deprecated/);
});
test('CSV formatting supports delimiters, headers, explicit mapping and worksheet selection', async () => {
  const book = new Workbook();
  book.addWorksheet('Skip');
  const s = book.addWorksheet('Selected');
  s.addRow(['a;b', 'c"d', false]);
  s.getRow(3).values = [1, 2, '=1+1'];
  const bytes = await book.csv.writeBuffer({
    sheetName: 'Selected',
    formatterOptions: {
      delimiter: ';',
      rowDelimiter: '\r\n',
      headers: ['A', 'B', 'C'],
      quoteHeaders: true,
      includeEndRowDelimiter: true,
      writeBOM: true,
    },
  });
  assert.deepEqual([...bytes.slice(0, 3)], [239, 187, 191]);
  assert.equal(decode(bytes), '"A";"B";"C"\r\n"a;b";"c""d";false\r\n;;\r\n1;2;=1+1\r\n');
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        sheetId: s.id,
        includeEmptyRows: false,
        map: (v, i) => (i === 0 ? 'mapped' : v),
        escapeFormulas: true,
      }),
    ),
    'mapped,"c""d",false\nmapped,2,\'=1+1',
  );
});
test('CSV custom dates, whitespace, comments, skip settings and zero-based mapping', async () => {
  const book = new Workbook();
  const s = await book.csv.read(
    Readable.from(['#skip\nignore;header\n 03/04/2024 ; 001 \n\nnext;2']),
    {
      dateFormats: ['DD/MM/YYYY'],
      parserOptions: { comment: '#', delimiter: ';', trim: true, skipRows: 1, ignoreEmpty: true },
    },
  );
  assert.equal(s.getCell('A1').value.getDate(), 3);
  assert.equal(s.getCell('B1').value, 1);
  assert.equal(
    decode(await book.csv.writeBuffer({ dateFormat: 'YYYY-MM-DD' })),
    '2024-04-03,1\nnext,2',
  );
  const ids = await book.csv.read(Readable.from(['001,2']), {
    map: (value, index) => (index ? Number(value) : value),
  });
  assert.deepEqual(ids.getRow(1).values, [, '001', 2]);
});
test('file and writable methods produce matching bytes and propagate errors', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'out.csv');
  const book = new Workbook();
  book.addWorksheet().addRow(['hello', '世界', 0]);
  await book.csv.writeFile(path);
  const copy = await new Workbook().csv.readFile(path);
  assert.deepEqual(copy.getRow(1).values, book.getWorksheet().getRow(1).values);
  const bytes = [];
  await book.csv.write(
    new Writable({
      write(chunk, _enc, done) {
        bytes.push(chunk);
        done();
      },
    }),
  );
  assert.equal(Buffer.concat(bytes).toString(), 'hello,世界,0');
  await assert.rejects(
    book.csv.write(
      new Writable({
        write(chunk, _enc, done) {
          done(new Error('sink error'));
        },
      }),
    ),
    /sink error/,
  );
});

test('CSV limits terminate the source and keep the import tab before a later worksheet', async () => {
  const w = new Workbook();
  let closed = false;
  const source = async function* () {
    try {
      yield '1,2\n';
      yield '3,4\n';
    } finally {
      closed = true;
    }
  };
  const first = await w.csv.read(source(), { parserOptions: { maxRows: 1 } });
  assert.ok(closed);
  assert.equal(first.rowCount, 1);
  const competing = async function* () {
    yield 'uncommitted';
    w.addWorksheet('Concurrent');
  };
  const imported = await w.csv.read(competing());
  assert.equal(imported.getCell('A1').value, 'uncommitted');
  assert.deepEqual(
    w.worksheets.map((s) => s.name),
    ['sheet1', 'sheet2', 'Concurrent'],
  );
});

test('parallel CSV imports fill one workbook in call order', async () => {
  const book = new Workbook();
  let release;
  const gate = new Promise((resolve) => (release = resolve));
  const slow = async function* () {
    await gate;
    yield 'a';
  };
  const first = book.csv.read(slow(), { sheetName: 'First' });
  const unnamed = book.csv.read(chunks('b'));
  assert.equal(book.getWorksheet('First').rowCount, 0);
  await unnamed;
  release();
  await first;
  assert.deepEqual(
    book.worksheets.map((s) => [s.name, s.getCell('A1').value]),
    [
      ['First', 'a'],
      ['sheet2', 'b'],
    ],
  );
});

test('a duplicate CSV sheet name fails before input, and a failed import frees its name', async () => {
  const book = new Workbook();
  let opened = 0;
  const input = async function* () {
    opened++;
    yield 'a\n"open';
  };
  const pending = book.csv.read(input(), { sheetName: 'Data' });
  await assert.rejects(
    book.csv.read(input(), { sheetName: 'data' }),
    /Worksheet name already exists: data/,
  );
  await assert.rejects(pending, SyntaxError);
  assert.equal(opened, 1);
  assert.deepEqual(book.worksheets, []);
  assert.equal((await book.csv.read(chunks('a'), { sheetName: 'Data' })).id, 1);
});
test('formatter transform supports callbacks and escaping formulas is opt-in', async () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['=1', '+2', '-3', '@name', -3]);
  assert.equal(decode(await book.csv.writeBuffer()), '=1,+2,-3,@name,-3');
  assert.equal(
    decode(await book.csv.writeBuffer({ escapeFormulas: true })),
    "'=1,'+2,'-3,'@name,-3",
  );
  const text = decode(
    await book.csv.writeBuffer({
      formatterOptions: { transform: (row, done) => done(null, [row[1], 'x,y']) },
    }),
  );
  assert.equal(text, '+2,"x,y"');
});

test('CSV byte and stream output stays UTF-8 regardless of file encoding hints', async () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['café 雪', 'naïve']);
  const expected = Buffer.from('\ufeffcafé 雪,naïve');
  for (const encoding of ['utf16le', 'latin1', 'bogus']) {
    const options = { encoding, formatterOptions: { writeBOM: true } };
    assert.deepEqual(await book.csv.writeBuffer(options), expected);
    const chunks = [];
    await book.csv.write(
      new Writable({
        write(chunk, _encoding, done) {
          chunks.push(chunk);
          done();
        },
      }),
      options,
    );
    assert.deepEqual(Buffer.concat(chunks), expected);
  }
});
test('CSV file output validates encoding before mapping or replacing an existing file', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-labels-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'data.csv');
  const book = new Workbook();
  book.addWorksheet().addRow(['雪']);
  for (const encoding of ['utf-8', 'ucs-2', 'latin1', 'base64url', '']) {
    await book.csv.writeFile(path, { encoding });
    assert.deepEqual(await readFile(path), Buffer.from('雪'));
  }
  for (const [encoding, code] of [
    ['bogus', 'ERR_INVALID_ARG_VALUE'],
    ['buffer', 'ERR_UNKNOWN_ENCODING'],
  ]) {
    assert.throws(
      () => book.csv.writeFile(path, { encoding, map: () => assert.fail('unexpected mapping') }),
      { name: 'TypeError', code },
    );
    assert.deepEqual(await readFile(path), Buffer.from('雪'));
  }
});

test('CSV whitespace outside quotes is separate from data even at byte boundaries', async () => {
  const book = new Workbook();
  const text = '\ufeff \t"  x,李  "\u00a0,  other  ,\t"a""b"\r\n  "two\r\nlines",  abc"def,  ""';
  const sheet = await book.csv.read(chunks(text), { map: (value) => value });
  assert.deepEqual(sheet.getRow(1).values, [, '  x,李  ', '  other  ', 'a"b']);
  assert.deepEqual(sheet.getRow(2).values, [, 'two\r\nlines', '  abc"def', '']);
  const custom = await book.csv.read(chunks("  'a\\'b'; \t' x '  "), {
    parserOptions: { quote: "'", escape: '\\', delimiter: ';', ltrim: true },
  });
  assert.deepEqual(custom.getRow(1).values, [, "a'b", 'x ']);
  const literal = await book.csv.read(chunks('  "a",b'), { parserOptions: { quote: null } });
  assert.equal(literal.getCell('A1').value, '  "a"');
});

test('CSV skipLines counts parsed records before headers, skipRows and maxRows', async () => {
  const book = new Workbook();
  const text = '# comment\r\n , \r\n "first\r\nrow",intro\r\nname,qty\r\nA,1\r\nB,2\r\nC,3';
  const sheet = await book.csv.read(chunks(text), {
    parserOptions: {
      comment: '#',
      ignoreEmpty: true,
      skipLines: 1,
      headers: true,
      skipRows: 1,
      maxRows: 1,
    },
  });
  assert.equal(sheet.rowCount, 1);
  assert.deepEqual(sheet.getRow(1).values, [, 'B', 2]);
});

test('CSV invalid spaced quotes and skipped record limits roll back the import', async () => {
  const book = new Workbook();
  book.addWorksheet('Original');
  for (const text of ['x,  "open', 'x, "a"  "b"', '  "a"junk,b']) {
    await assert.rejects(book.csv.read(chunks(text)), SyntaxError);
  }
  await assert.rejects(
    book.csv.read(chunks('a,b,c\n1,2'), { maxCells: 2, parserOptions: { skipLines: 1 } }),
    /field limit/,
  );
  assert.equal(book.worksheets.length, 1);
});

test('unquoted TSV preserves literal quotes and JSON across UTF-8 chunk boundaries', async () => {
  const workbook = new Workbook();
  const parserOptions = { delimiter: '\t', quote: false };
  const sheet = await workbook.csv.read(
    chunks('"李"\t{"formula":"6*7","result":42}\r\n"left\t"literal"'),
    {
      parserOptions,
      sheetName: 'TSV',
      map: (value, index) => (index === 1 && value.startsWith('{') ? JSON.parse(value) : value),
    },
  );
  assert.deepEqual(sheet.getRow(1).values.slice(1), ['"李"', { formula: '6*7', result: 42 }]);
  assert.deepEqual(sheet.getRow(2).values.slice(1), ['"left', '"literal"']);
  await assert.rejects(
    workbook.csv.read(chunks('ok\t{}\nfailed\t{'), {
      parserOptions,
      map: (value, index) => (index ? (JSON.parse(value).text ?? null) : value),
    }),
    SyntaxError,
  );
  assert.deepEqual(workbook.worksheets, [sheet]);
  await assert.rejects(
    workbook.csv.read(chunks('"a\tb"'), {
      parserOptions,
      maxCells: 1,
    }),
    /field limit/,
  );
  assert.deepEqual(workbook.worksheets, [sheet]);
});

test('CSV converts partial dates after number detection even across input chunks', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2024, 6, 13, 12) });
  const book = new Workbook();
  const sheet = await book.csv.read(chunks('02-29,13:14,09,02-30'), {
    dateFormats: ['MM-DD', 'HH:mm', 'DD'],
  });
  assert.deepEqual(sheet.getRow(1).values, [
    ,
    new Date(2024, 1, 29),
    new Date(2024, 6, 13, 13, 14),
    9,
    '02-30',
  ]);
});

test('CSV readers pass a live source record and capture the mapper once per operation', async () => {
  const book = new Workbook();
  let accesses = 0;
  const calls = [],
    records = [];
  const imported = await book.csv.read(chunks('A,old,skip,C\nD,old,skip,F'), {
    get map() {
      accesses++;
      return function (value, index, record) {
        assert.equal(this, undefined);
        assert.equal(arguments.length, 3);
        calls.push([index, value]);
        if (index === 0) {
          records.push(record);
          record[1] = value + '!';
          delete record[2];
          record.push('ignored');
        }
        assert.equal(records.at(-1), record);
        return value;
      };
    },
  });
  assert.equal(accesses, 1);
  assert.notEqual(records[0], records[1]);
  assert.deepEqual(calls, [
    [0, 'A'],
    [1, 'A!'],
    [3, 'C'],
    [0, 'D'],
    [1, 'D!'],
    [3, 'F'],
  ]);
  assert.deepEqual(imported.getRow(1).values, [, 'A', 'A!', , 'C']);
  assert.deepEqual(imported.getRow(2).values, [, 'D', 'D!', , 'F']);
});

test('CSV writer mappers edit a sparse record without changing the sheet', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet('Data');
  sheet.addRow([1, , 3, 4]);
  sheet.addRow([5, , 7, 8]);
  let reads = 0;
  const calls = [],
    rows = [];
  const bytes = await book.csv.writeBuffer({
    get map() {
      reads++;
      return function (value, index, row) {
        assert.equal(this, undefined);
        assert.equal(arguments.length, 3);
        calls.push([index, value]);
        if (index === 0) {
          rows.push(row);
          assert.equal(1 in row, false);
          row[1] = value + 1;
          delete row[2];
          row.push('ignored');
        }
        assert.equal(row, rows.at(-1));
        return value;
      };
    },
  });
  assert.equal(reads, 1);
  assert.notEqual(rows[0], rows[1]);
  assert.deepEqual(calls, [
    [0, 1],
    [1, 2],
    [3, 4],
    [0, 5],
    [1, 6],
    [3, 8],
  ]);
  assert.equal(decode(bytes), '1,2,,4\n5,6,,8');
  assert.deepEqual(sheet.getRow(1).values, [, 1, , 3, 4]);
  assert.deepEqual(sheet.getRow(2).values, [, 5, , 7, 8]);
});

test('CSV mapper edits cannot bypass raw field limits or cancellation', async () => {
  const book = new Workbook();
  const controller = new AbortController();
  let calls = 0;
  await assert.rejects(
    book.csv.read(chunks('a,b,c'), {
      maxCells: 2,
      map(value) {
        calls++;
        return value;
      },
    }),
    /field limit/,
  );
  assert.equal(calls, 0);
  await assert.rejects(
    book.csv.read(chunks('a,b,c'), {
      signal: controller.signal,
      map(value, index, row) {
        calls++;
        row[2] = 'changed';
        controller.abort();
        return value;
      },
    }),
    { name: 'AbortError' },
  );
  assert.equal(calls, 1);
  assert.deepEqual(book.worksheets, []);
});

test('blank CSV lines keep row positions without invoking a mapper or inventing zeros', async () => {
  const text = '\ufeff \r\n\t\r\n\n\u00a0\u3000\n7\r\n   ';
  const book = new Workbook();
  const sheet = await book.csv.read(chunks(text));
  assert.equal(sheet.rowCount, 5);
  assert.equal(sheet.actualRowCount, 1);
  for (let number = 1; number <= 4; number++) assert.equal(sheet.getRow(number).cellCount, 0);
  assert.equal(sheet.getCell('A5').value, 7);
  const seen = [];
  const mapped = await book.csv.read(chunks(text), {
    map(value, index, row) {
      seen.push([value, index, row.length]);
      return value;
    },
  });
  assert.deepEqual(seen, [['7', 0, 1]]);
  assert.equal(mapped.getCell('A5').value, '7');
  const copy = (await new Workbook().xlsx.load(await book.xlsx.writeBuffer())).getWorksheet();
  assert.equal(copy.getCell('A1').value, null);
  assert.equal(copy.getCell('A5').value, 7);
  const empty = await book.csv.read(chunks('  '));
  assert.equal(empty.rowCount, 0);
});

test('CSV whitespace handling distinguishes the first unquoted field and explicit empty strings', async () => {
  const records = [];
  const sheet = await new Workbook().csv.read(
    chunks('  ,x,  \r\n"  ",  ,\n"",2\n  ""\n  x ,y\n  ,'),
    {
      map(value, i, row) {
        if (i === 0) records.push([...row]);
        return value;
      },
    },
  );
  assert.deepEqual(records, [
    ['', 'x', '  '],
    ['  ', '  ', ''],
    ['', '2'],
    [''],
    ['  x ', 'y'],
    ['', ''],
  ]);
  assert.equal(sheet.getCell('A4').value, '');
  const tab = await new Workbook().csv.read(chunks('\t1\n \t2\n" "'), {
    parserOptions: { delimiter: '\t' },
    map: (v) => v,
  });
  assert.deepEqual(tab.getRow(1).values, [, '', '1']);
  assert.deepEqual(tab.getRow(2).values, [, '', '2']);
  assert.equal(tab.getCell('A3').value, ' ');
});

test('blank CSV records respect skip and row settings and still consume input budgets', async () => {
  const book = new Workbook();
  const text = ' \r\n7\n  \n8\n';
  const sheet = await book.csv.read(chunks(text), {
    parserOptions: { skipLines: 1, skipRows: 1, maxRows: 1 },
  });
  assert.equal(sheet.rowCount, 1);
  assert.equal(sheet.actualRowCount, 0);
  const data = await book.csv.read(chunks(text), {
    parserOptions: { ignoreEmpty: true, skipLines: 1 },
  });
  assert.equal(data.getCell('A1').value, 8);
  await assert.rejects(book.csv.read(chunks('\n \n'), { maxCells: 1 }), /field limit/);
  await assert.rejects(book.csv.read(chunks('  '), { maxInputBytes: 1 }), /byte limit/);
  assert.deepEqual(book.worksheets, [sheet, data]);
});

test('CSV output falls back from an empty name to the ID or lowest remaining ID', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Temporary');
  const other = book.addWorksheet('Second');
  other.addRow(['explicit', 2]);
  book.removeWorksheet(original.id);
  const replacement = book.addWorksheet('First');
  replacement.addRow(['default', 1]);
  assert.equal(book.worksheets[0], other);
  assert.equal(replacement.id, 1);
  const output = async (options) => decode(await book.csv.writeBuffer(options));
  assert.equal(await output({ sheetName: '', sheetId: other.id }), 'explicit,2');
  assert.equal(await output({ sheetName: '' }), 'default,1');
  assert.equal(await output({ sheetName: '', sheetId: 0 }), '');
  assert.equal(await output({ sheetName: 'Second', sheetId: replacement.id }), 'explicit,2');
  for (const sheetName of ['second', 'Missing', ' ', '2']) {
    assert.equal(await output({ sheetName, sheetId: other.id }), '');
  }
  book.removeWorksheet(replacement.id);
  assert.equal(await output({ sheetName: '' }), 'explicit,2');
  book.removeWorksheet(other.id);
  assert.equal(await output({ sheetName: '' }), '');
});

test('CSV output resolves each selector once and skips the ID for a nonempty name', async () => {
  const book = new Workbook();
  book.addWorksheet('One').addRow(['first']);
  book.addWorksheet('Two').addRow(['second']);
  for (const [name, expected] of [
    ['One', 'first'],
    ['Missing', ''],
    ['', 'second'],
  ]) {
    const calls = [];
    const bytes = await book.csv.writeBuffer({
      get sheetName() {
        calls.push('name');
        return name;
      },
      get sheetId() {
        calls.push('id');
        return 2;
      },
    });
    assert.deepEqual(calls, name ? ['name'] : ['name', 'id']);
    assert.equal(decode(bytes), expected);
  }
});

test('CSV conversion checks explicit date formats after numbers and before booleans and errors', async (t) => {
  t.mock.timers.enable({ apis: ['Date'], now: new Date(2024, 6, 13, 12) });
  const book = new Workbook();
  const input = 'true,false,#N/A,#REF!,09,1e3,,text';
  const dateFormats = ['[09]', '[1e3]', '[true]', '[#N/A]'];
  const sheet = await book.csv.read(chunks(input), { dateFormats });
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  for (const source of [sheet, copy.getWorksheet()]) {
    assert.deepEqual(source.getRow(1).values, [
      ,
      new Date(2024, 6, 13),
      false,
      new Date(2024, 6, 13),
      { error: '#REF!' },
      9,
      1000,
      ,
      'text',
    ]);
  }
  const original = await book.csv.read(chunks(input), { dateFormats, map: (value) => value });
  assert.deepEqual(original.getRow(1).values.slice(1), input.split(','));
});

test('CSV captures the date format list once before the mapper, including on empty input', async () => {
  for (const input of ['', '2024-07-10,2024-07-10\n2024-07-10']) {
    for (const mapped of [false, true]) {
      const trace = [];
      const sheet = await new Workbook().csv.read(chunks(input), {
        get dateFormats() {
          trace.push('formats');
          return trace.length === 1 ? ['YYYY-MM-DD'] : [];
        },
        get map() {
          trace.push('map');
          return mapped ? (value) => value : undefined;
        },
      });
      assert.deepEqual(trace, ['formats', 'map']);
      if (input) {
        for (const ref of ['A1', 'B1', 'A2'])
          assert.deepEqual(sheet.getCell(ref).value, mapped ? '2024-07-10' : new Date(2024, 6, 10));
      }
    }
  }
});

test('a failed dateFormats getter leaves the workbook and input alone', async () => {
  const book = new Workbook();
  const first = book.addWorksheet('Existing');
  let started = false;
  const failure = new Error('format settings unavailable');
  const input = (async function* () {
    started = true;
    yield '2024-07-10';
  })();
  await assert.rejects(
    book.csv.read(input, {
      get dateFormats() {
        throw failure;
      },
    }),
    (error) => error === failure,
  );
  assert.equal(started, false);
  assert.deepEqual(book.worksheets, [first]);
});

test('CSV conversion keeps the original format array and observes edits to its entries', async () => {
  const formats = ['YYYY-MM-DD'];
  const options = { dateFormats: formats };
  const input = (async function* () {
    yield '2024-07-10\n';
    options.dateFormats = [];
    formats[0] = 'DD/MM/YYYY';
    yield '11/07/2024\n2024-07-12';
  })();
  const sheet = await new Workbook().csv.read(input, options);
  assert.deepEqual(sheet.getCell('A1').value, new Date(2024, 6, 10));
  assert.deepEqual(sheet.getCell('A2').value, new Date(2024, 6, 11));
  assert.equal(sheet.getCell('A3').value, '2024-07-12');
});

test('CSV parser captures trimming and blank row settings before reading the first chunk', async () => {
  const book = new Workbook();
  const parserOptions = { trim: true, ignoreEmpty: true };
  const data = ' 李 , " café " \r\n  \r\n next , last ';
  const options = {
    parserOptions,
    map(value) {
      parserOptions.trim = parserOptions.ignoreEmpty = false;
      return value;
    },
  };
  const first = await book.csv.read(chunks(data), options);
  assert.equal(first.rowCount, 2);
  assert.deepEqual(first.getRow(1).values.slice(1), ['李', 'café']);
  assert.deepEqual(first.getRow(2).values.slice(1), ['next', 'last']);
  const next = await book.csv.read(chunks(data), options);
  assert.equal(next.rowCount, 3);
  assert.deepEqual(next.getRow(3).values.slice(1), [' next ', ' last ']);
});

test('CSV parser reads supported settings once and keeps the original header callback', async () => {
  const book = new Workbook();
  const seen = new Map();
  const settings = {
    trim: false,
    ltrim: true,
    rtrim: true,
    quote: '"',
    ignoreEmpty: true,
    strictColumnHandling: false,
    discardUnmappedColumns: true,
    renameHeaders: false,
    headers(values) {
      assert.equal(this, options);
      assert.deepEqual(values, ['a', 'b']);
      settings.discardUnmappedColumns = false;
      settings.strictColumnHandling = true;
      return values;
    },
  };
  const options = new Proxy(settings, {
    get(target, key, receiver) {
      if (Object.hasOwn(target, key)) seen.set(key, (seen.get(key) ?? 0) + 1);
      return Reflect.get(target, key, receiver);
    },
  });
  async function* input() {
    settings.headers = () => assert.fail('used the replacement callback');
    yield ' a , b \n 1 , 2 , 3 \n4,5';
  }
  const sheet = await book.csv.read(input(), { parserOptions: options });
  assert.deepEqual(sheet.getRow(1).values.slice(1), [1, 2]);
  assert.deepEqual(sheet.getRow(2).values.slice(1), [4, 5]);
  for (const key of Object.keys(settings)) assert.equal(seen.get(key), 1, key);
});

test('CSV parser option errors precede input access and leave the workbook unchanged', async () => {
  const book = new Workbook();
  const original = book.addWorksheet('Original');
  const failure = new Error('unavailable');
  let opened = false;
  async function* input() {
    opened = true;
    yield 'x';
  }
  await assert.rejects(
    book.csv.read(input(), {
      parserOptions: {
        get trim() {
          throw failure;
        },
      },
    }),
    (error) => error === failure,
  );
  assert.equal(opened, false);
  assert.deepEqual(book.worksheets, [original]);
});

test('CSV export writes the plain text of rich text cells', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow([
    { richText: [{ text: 'a,' }, { font: { bold: true }, text: 'b' }] },
    { richText: [{ text: '=1' }] },
    { richText: [] },
  ]);
  assert.equal(decode(await book.csv.writeBuffer()), '"a,b",=1,');
  assert.equal(decode(await book.csv.writeBuffer({ escapeFormulas: true })), '"a,b",\'=1,');
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  assert.equal(decode(await copy.csv.writeBuffer()), '"a,b",=1,');
});

test('CSV export keeps every blank row before the first data row', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.getCell('A3').value = 'name';
  sheet.getCell('A5').value = 'last';
  const bytes = await book.csv.writeBuffer();
  assert.equal(decode(bytes), '\n\nname\n\nlast');
  const copy = await new Workbook().csv.read(chunks(decode(bytes)));
  assert.equal(copy.getCell('A3').value, 'name');
  assert.equal(copy.getCell('A5').value, 'last');
  assert.equal(decode(await book.csv.writeBuffer({ includeEmptyRows: false })), 'name\nlast');
  const write = async (formatterOptions) =>
    decode(await book.csv.writeBuffer({ formatterOptions }));
  // Headers taken from the sheet stay on their row, and blank rows name none.
  assert.equal(await write({ headers: true }), '\n\nname\n\nlast');
  assert.equal(await write({ headers: true, writeHeaders: false }), '\n\nname\n\nlast');
  // An added header line takes the place of the first blank row, as in ExcelJS.
  assert.equal(await write({ headers: ['h'] }), 'h\n\nname\n\nlast');
});

test('CSV export adds inferred headers after leading blank rows', async () => {
  const book = new Workbook();
  book.addWorksheet().getCell('A2').value = 'x';
  const transform = (row) => (row.length ? { id: row[0] } : row);
  assert.equal(
    decode(await book.csv.writeBuffer({ formatterOptions: { headers: true, transform } })),
    'id\nx',
  );
});

test('CSV methods take null options and a null date format list as unset', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'excelts-csv-null-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'data.csv');
  const book = new Workbook();
  const sheet = await book.csv.read(chunks('2024-07-10'), null);
  assert.deepEqual(sheet.getCell('A1').value, new Date(2024, 6, 10));
  const dated = await book.csv.read(chunks('2024-07-10'), { dateFormats: null });
  assert.deepEqual(dated.getCell('A1').value, new Date(2024, 6, 10));
  const options = { dateFormat: 'YYYY' };
  assert.equal(decode(await book.csv.writeBuffer(options)), '2024');
  assert.match(decode(await book.csv.writeBuffer(null)), /^2024-07-10T/);
  await book.csv.writeFile(path, null);
  assert.equal((await new Workbook().csv.readFile(path, null)).rowCount, 1);
  const written = [];
  await book.csv.write(
    new Writable({
      write(chunk, _encoding, done) {
        written.push(chunk);
        done();
      },
    }),
    null,
  );
  assert.deepEqual(Buffer.concat(written), await readFile(path));
});

test('CSV parser settings are read as loosely as ExcelJS reads them', async () => {
  const read = async (parserOptions) => {
    const sheet = await new Workbook().csv.read(chunks('"a""b",#x\n"c",d\n'), { parserOptions });
    const rows = [];
    sheet.eachRow((row) => rows.push(row.values.slice(1)));
    return rows;
  };
  const both = [
    ['a"b', '#x'],
    ['c', 'd'],
  ];
  assert.deepEqual(await read({ maxRows: '1' }), [both[0]]);
  for (const maxRows of [false, -1, Infinity, '0', null]) {
    assert.deepEqual(await read({ maxRows }), both);
  }
  assert.deepEqual(await read({ skipRows: '1' }), [both[1]]);
  assert.deepEqual(await read({ skipLines: false, skipRows: -1 }), both);
  assert.deepEqual(await read({ skipLines: Infinity }), []);
  for (const parserOptions of [{ escape: null }, { delimiter: null }]) {
    assert.deepEqual(await read(parserOptions), both);
  }
  for (const comment of ['', false, null]) assert.deepEqual(await read({ comment }), both);
  for (const quote of ['', 0]) {
    assert.deepEqual(await read({ quote }), [
      ['"a""b"', '#x'],
      ['"c"', 'd'],
    ]);
  }
  for (const escape of ['', false]) await assert.rejects(read({ escape }), SyntaxError);
  for (const parserOptions of [{ maxRows: 'many' }, { skipRows: 1.5 }, { comment: '##' }]) {
    await assert.rejects(read(parserOptions), RangeError);
  }
});

test('CSV formatter flags are read for truth, as ExcelJS reads them', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRows([
    ['a', 'b'],
    ['c', 1],
  ]);
  const write = async (formatterOptions) =>
    decode(await book.csv.writeBuffer({ formatterOptions }));
  // A number is neither a list nor a map of columns, so ExcelJS quotes nothing.
  for (const quoteColumns of [1, 0, null, { a: 0 }]) {
    assert.equal(await write({ quoteColumns }), 'a,b\nc,1');
  }
  for (const quoteColumns of [{ a: 1 }, [1, 0]]) {
    assert.equal(await write({ quoteColumns }), '"a",b\n"c",1');
  }
  assert.equal(
    await write({ quoteColumns: true, quoteHeaders: null, headers: ['h', 'i'] }),
    '"h","i"\n"a","b"\n"c","1"',
  );
  for (const writeHeaders of [0, '', false]) {
    assert.equal(await write({ writeHeaders, headers: ['h', 'i'] }), 'a,b\nc,1');
  }
  assert.equal(await write({ writeHeaders: null, headers: ['h', 'i'] }), 'h,i\na,b\nc,1');
  assert.equal(await write({ delimiter: null, rowDelimiter: null, escape: null }), 'a,b\nc,1');
});

test('CSV cell text limit applies to the value that reaches the cell', async () => {
  const book = new Workbook();
  const long = 'x'.repeat(40000);
  const sheet = await book.csv.read(chunks(`"${long}",${long}`), {
    map: (value) => value.slice(0, 3),
  });
  assert.deepEqual(sheet.getRow(1).values, [, 'xxx', 'xxx']);
  const parsed = await book.csv.read(chunks(`{"a":1${' '.repeat(40000)}}`), {
    map: (value) => JSON.parse(value).a,
  });
  assert.equal(parsed.getCell('A1').value, 1);
  const full = await book.csv.read(chunks('x'.repeat(32767)));
  assert.equal(full.getCell('A1').value.length, 32767);
  for (const options of [{}, { map: (value) => value }, { map: () => long }]) {
    await assert.rejects(book.csv.read(chunks(long), options), /CSV cell text limit exceeded/);
  }
  assert.equal(book.worksheets.length, 3);
});

test('blanks, radix literals and integers that would lose digits stay text', async () => {
  const kept = ['   ', '\t', '0x1F', '0X1f', '0b11', '0o17', '9007199254740992'];
  kept.push('-9007199254740993', '+56343416020533614003');
  const numbers = [
    ['0012', 12],
    [' 7 ', 7],
    ['-9007199254740991', -9007199254740991],
    ['1.5e20', 1.5e20],
    ['+3.5', 3.5],
    ['.5', 0.5],
    ['90071992547409.93', 90071992547409.93],
  ];
  const fields = [...kept, ...numbers.map(([text]) => text)];
  const sheet = await new Workbook().csv.read(
    Readable.from([fields.map((field) => `"${field}"`).join(',')]),
  );
  assert.deepEqual(sheet.getRow(1).values.slice(1), [...kept, ...numbers.map(([, n]) => n)]);
});

test('a CSV with more records than a sheet has rows fails instead of losing the rest', async () => {
  const height = 1_048_576;
  const read = (tail, options) => {
    const book = new Workbook();
    const reading = book.csv.read(
      Readable.from(['\n'.repeat(height - 1) + 'last\n', tail]),
      options,
    );
    return reading.then(
      (sheet) => [sheet.rowCount, sheet.getCell(height, 1).value],
      (error) => {
        assert.equal(book.worksheets.length, 0);
        throw error;
      },
    );
  };
  // Empty lines at the end of a full sheet hold nothing that could be lost.
  assert.deepEqual(await read('\n\r\n,\n  \n""'), [height, 'last']);
  assert.deepEqual(await read('more', { parserOptions: { maxRows: height } }), [height, 'last']);
  for (const [tail, options] of [
    ['more'],
    ['\n\n,more\n'],
    ['more', { parserOptions: { maxRows: height + 1 } }],
    [',\n', { map: (value) => value || 'filled' }],
  ])
    await assert.rejects(read(tail, options), {
      name: 'RangeError',
      message: 'Row must be an integer from 1 to 1048576',
    });
});
