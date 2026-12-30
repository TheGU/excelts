import test from 'node:test';
import assert from 'node:assert/strict';
import { Workbook } from '@thegu/excelts';

const decode = (bytes) => new TextDecoder().decode(bytes);

function workbook() {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow([1, 'Ada']);
  sheet.addRow([2, 'Ben']);
  return book;
}

test('CSV transforms support object maps, pair lists, headers and quote maps', async () => {
  const book = workbook();
  const transform = (row) => ({ id: row[0], name: row[1] });
  const pairs = (row) => [
    ['id', row[0]],
    ['name', row[1]],
  ];
  for (const map of [transform, pairs]) {
    assert.equal(
      decode(
        await book.csv.writeBuffer({
          formatterOptions: {
            headers: true,
            quoteColumns: { name: true },
            transform: map,
          },
        }),
      ),
      'id,"name"\n1,"Ada"\n2,"Ben"',
    );
  }
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        formatterOptions: {
          headers: ['name', 'id'],
          quoteColumns: { name: true },
          transform,
        },
      }),
    ),
    '"name",id\n"Ada",1\n"Ben",2',
  );
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        formatterOptions: {
          headers: ['name', 'id'],
          transform: pairs,
        },
      }),
    ),
    'name,id\n1,Ada\n2,Ben',
  );
});

test('CSV callback transforms can omit rows and propagate errors', async () => {
  const book = workbook();
  const skipped = await book.csv.writeBuffer({
    formatterOptions: {
      transform(row, done) {
        done(null, row[0] === 1 ? undefined : row);
      },
    },
  });
  assert.equal(decode(skipped), '2,Ben');
  await assert.rejects(
    book.csv.writeBuffer({
      formatterOptions: {
        transform(_row, done) {
          done(new Error('transform failed'));
        },
      },
    }),
    /transform failed/,
  );
});

test('CSV transform rejects invalid results and reads quote settings loosely', async () => {
  const book = workbook();
  await assert.rejects(
    book.csv.writeBuffer({
      formatterOptions: {
        transform() {
          return 42;
        },
      },
    }),
  );
  // ExcelJS takes a number here without complaint and quotes nothing.
  const bytes = await book.csv.writeBuffer({
    formatterOptions: { quoteColumns: 1, transform: (row) => row },
  });
  assert.equal(decode(bytes), '1,Ada\n2,Ben');
});

test('inferred columns remain in order, skip null results and exclude inherited values', async () => {
  const book = workbook();
  const write = async (formatterOptions) =>
    decode(await book.csv.writeBuffer({ formatterOptions }));
  assert.equal(
    await write({ transform: ([id, name]) => (id === 1 ? { id, name } : { name, id, extra: 1 }) }),
    '1,Ada\n2,Ben',
  );
  assert.equal(await write({ transform: () => null, headers: ['h'] }), '');
  assert.equal(
    await write({ transform: () => null, headers: ['h'], alwaysWriteHeaders: true }),
    'h',
  );
  assert.equal(
    await write({ headers: ['toString', 'name'], transform: async ([, name]) => ({ name }) }),
    'toString,name\n,Ada\n,Ben',
  );
  await assert.rejects(
    write({
      transform: async (_row, _done) => {
        throw new Error('async callback failed');
      },
    }),
    /async callback failed/,
  );
});

test('CSV header visibility preserves plain array widths and projects transformed keys', async () => {
  const book = workbook();
  const write = async (formatterOptions) =>
    decode(await book.csv.writeBuffer({ formatterOptions }));
  assert.equal(await write({ headers: ['id'], writeHeaders: false }), '1,Ada\n2,Ben');
  assert.equal(
    await write({
      headers: ['name', 'id'],
      writeHeaders: false,
      transform: ([id, name]) => ({ name, id }),
    }),
    'Ada,1\nBen,2',
  );
  assert.equal(
    await write({
      headers: true,
      writeHeaders: false,
      quoteHeaders: true,
      quoteColumns: { Ada: true },
    }),
    '1,"Ada"\n2,"Ben"',
  );
  assert.equal(await write({ quoteColumns: { Ada: true } }), '1,"Ada"\n2,"Ben"');
  assert.equal(await write({ headers: true, quoteHeaders: true }), '"1","Ada"\n2,Ben');
});

test('CSV byte order mark follows input records and final delimiters apply to empty output', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const write = async (formatterOptions) =>
    Buffer.from(await book.csv.writeBuffer({ formatterOptions })).toString();
  assert.equal(await write({ headers: ['id'], alwaysWriteHeaders: true, writeBOM: true }), 'id');
  assert.equal(await write({ includeEndRowDelimiter: true, rowDelimiter: '\r\n' }), '\r\n');
  await assert.rejects(write({ alwaysWriteHeaders: true }), /headers/i);
  sheet.addRow(['drop']);
  assert.equal(
    await write({ transform: (_row) => null, writeBOM: true, includeEndRowDelimiter: true }),
    '\ufeff\n',
  );
});

test('CSV quotes separator characters, skips sparse holes and strips NUL before formula escaping', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  sheet.addRow(['a|b', 'c!d', 'e?f', 'g']);
  sheet.addRow([null, 'y', null, 'x']);
  assert.equal(
    decode(await book.csv.writeBuffer({ formatterOptions: { rowDelimiter: '!?' } })),
    '"a|b","c!d","e?f",g!?,y,,x',
  );
  assert.equal(
    decode(await book.csv.writeBuffer({ formatterOptions: { quoteColumns: true } })),
    '"a|b","c!d","e?f","g"\n,"y",,"x"',
  );
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        escapeFormulas: true,
        formatterOptions: { transform: (_row) => ['\0=1', 'a\0b'] },
      }),
    ),
    "'=1,ab\n'=1,ab",
  );
});

test('CSV formatters use literal separators, quotes and escape tokens', async () => {
  const book = new Workbook();
  book.addWorksheet().addRow(['a:b', 'xx', 'row', 'plain']);
  assert.equal(
    decode(
      await book.csv.writeBuffer({
        formatterOptions: { delimiter: '::', quote: 'xx', escape: 'zz' },
      }),
    ),
    'xxa:bxx::xxzzxxxx::row::plain',
  );
  for (const formatterOptions of [
    { delimiter: '' },
    { delimiter: '"', quote: '"' },
    { rowDelimiter: '' },
  ])
    await assert.rejects(book.csv.writeBuffer({ formatterOptions }), RangeError);
});

test('CSV byte-mode formatting rejects array records after mapping and before transforming', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  let maps = 0,
    transforms = 0;
  const options = {
    map: (x) => {
      maps++;
      return x;
    },
    formatterOptions: {
      objectMode: false,
      transform: (row) => {
        transforms++;
        return row;
      },
    },
  };
  assert.equal(decode(await book.csv.writeBuffer(options)), '');
  sheet.addRow(['x', 'y']);
  await assert.rejects(book.csv.writeBuffer(options), {
    name: 'TypeError',
    code: 'ERR_INVALID_ARG_TYPE',
  });
  assert.deepEqual([maps, transforms], [2, 0]);
});

test('CSV export captures date format and gap settings before callbacks and refreshes them per write', async () => {
  const book = new Workbook();
  const sheet = book.addWorksheet();
  const stamp = new Date('2024-01-02T03:04:05Z');
  sheet.addRow([stamp, stamp]);
  sheet.getCell('A4').value = stamp;
  const options = {
    dateFormat: 'YYYY',
    dateUTC: true,
    includeEmptyRows: true,
    formatterOptions: {
      async transform(row) {
        await Promise.resolve();
        options.dateFormat = 'MM';
        options.includeEmptyRows = false;
        return row;
      },
    },
  };
  assert.equal(decode(await book.csv.writeBuffer(options)), '2024,2024\n\n\n2024');
  assert.equal(decode(await book.csv.writeBuffer(options)), '01,01\n01');
  const mapped = {
    map() {
      mapped.includeEmptyRows = false;
      return 'mapped';
    },
    includeEmptyRows: true,
  };
  assert.equal(decode(await book.csv.writeBuffer(mapped)), 'mapped,mapped\n\n\nmapped');
});

test('CSV transforms cannot switch output flags midway through an export', async () => {
  const book = new Workbook();
  book.addWorksheet().addRows([['=1+2'], ['+4']]);
  const options = {
    escapeFormulas: true,
    formatterOptions: {
      headers: ['Value'],
      writeBOM: true,
      includeEndRowDelimiter: true,
      objectMode: true,
      transform(row) {
        options.escapeFormulas = false;
        Object.assign(options.formatterOptions, {
          writeBOM: false,
          includeEndRowDelimiter: false,
          objectMode: false,
        });
        return row;
      },
    },
  };
  const bytes = await book.csv.writeBuffer(options);
  assert.equal(
    new TextDecoder('utf-8', { ignoreBOM: true }).decode(bytes),
    "\ufeffValue\n'=1+2\n'+4\n",
  );
  const empty = {
    headers: ['Value'],
    alwaysWriteHeaders: false,
    transform() {
      empty.alwaysWriteHeaders = true;
      return null;
    },
  };
  assert.equal(decode(await book.csv.writeBuffer({ formatterOptions: empty })), '');
});

test('CSV formatter captures scalar settings and the header list once', async () => {
  const seen = [];
  const options = {
    get quote() {
      seen.push('quote');
      return '"';
    },
    get headers() {
      seen.push('headers');
      return ['Id', 'Name'];
    },
    get objectMode() {
      seen.push('mode');
      return true;
    },
  };
  assert.equal(
    decode(await workbook().csv.writeBuffer({ formatterOptions: options })),
    'Id,Name\n1,Ada\n2,Ben',
  );
  assert.deepEqual(seen.sort(), ['headers', 'mode', 'quote']);
});

test('CSV transform results that are false or empty skip the row', async () => {
  const book = workbook();
  const write = async (transform) =>
    decode(await book.csv.writeBuffer({ formatterOptions: { transform } }));
  assert.equal(await write((row) => row[0] !== 1 && row), '2,Ben');
  assert.equal(await write((row, done) => done(null, row[0] === 1 && row)), '1,Ada');
  for (const skipped of [false, '', 0, null, undefined]) {
    assert.equal(await write(() => skipped), '');
  }
});
