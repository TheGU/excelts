import { byteChunk } from '../core/bytes.js';
import { MAX_COLUMNS, MAX_ROWS } from '../core/address.js';
import { ErrorValue } from '../core/enums.js';
import { defaultCellLimit } from '../core/limits.js';
import { checkedError, type CellValue } from '../core/value.js';
import type { Worksheet } from '../core/worksheet.js';
import { looseNumber } from '../core/loose.js';
import { sourceChunks } from '../platform/streams.js';
import { csvDecoder } from './decode.js';
import { parseCsvDate } from './dates.js';
import type { CsvReadOptions } from './types.js';

const errors = new Set<string>(Object.values(ErrorValue));
function convert(value: string, formats: readonly string[] | undefined): CellValue {
  if (!value) return null;
  const numeric = Number(value);
  // Number also reads blanks and 0x literals, and rounds long integers such as IDs.
  if (
    Number.isFinite(numeric) &&
    !/^\s*(?:$|0[box])/i.test(value) &&
    (Number.isSafeInteger(numeric) || !/^\s*[+-]?\d+\s*$/.test(value))
  )
    return numeric;
  // An explicit literal date format can also match a boolean or error label.
  const date = parseCsvDate(value, formats);
  if (date) return date;
  if (value === 'false' || value === 'true') return value === 'true';
  if (errors.has(value)) return checkedError(value);
  return value;
}

function size(value: number, min = 0): number {
  if (!Number.isSafeInteger(value) || value < min) throw new RangeError('Invalid CSV limit');
  return value;
}

// fast-csv compares record counts loosely: false and negative numbers count
// nothing, and Infinity counts every record.
function records(value: unknown): number {
  const count = value === false ? 0 : (looseNumber(value) ?? 0);
  if (count === Infinity) return count;
  return count < 0 ? 0 : size(count);
}

async function nextChunk<T>(iterator: AsyncIterator<T>, signal: AbortSignal) {
  signal.throwIfAborted();
  let abort: (() => void) | undefined;
  try {
    return await new Promise<IteratorResult<T>>((resolve, reject) => {
      abort = () => reject(signal.reason);
      signal.addEventListener('abort', abort, { once: true });
      // Install the listener first. A user iterator can abort inside next().
      Promise.resolve(iterator.next()).then(resolve, reject);
    });
  } finally {
    if (abort) signal.removeEventListener('abort', abort);
  }
}

export async function readCsv(
  open: () => AsyncIterable<Uint8Array | string>,
  sheet: Worksheet,
  options: CsvReadOptions,
): Promise<void> {
  const { signal, dateFormats, map } = options;
  const parser = options.parserOptions ?? {};
  // Capture field and record settings before the source or a mapper can change them.
  const {
    quote: quoteSetting = '"',
    trim,
    ltrim,
    rtrim,
    ignoreEmpty,
    headers,
    renameHeaders,
    strictColumnHandling,
    discardUnmappedColumns,
  } = parser;
  // The ExcelJS TSV example uses false as the unquoted mode also exposed as null.
  // As in fast-csv, an empty or false setting switches quoting off.
  const quote = quoteSetting || null;
  const delimiter = parser.delimiter ?? ',';
  // As in fast-csv, an unset escape is the quote and an empty one is none.
  const escape = (parser.escape ?? quote) || null;
  const comment = parser.comment || null;
  for (const symbol of [delimiter, quote, escape, comment]) {
    if (
      symbol != null &&
      (typeof symbol !== 'string' || symbol.length !== 1 || /[\r\n]/.test(symbol))
    )
      throw new RangeError('Invalid CSV delimiter, quote or escape');
  }
  if (delimiter === quote || delimiter === comment || (quote !== null && delimiter === escape))
    throw new RangeError('Conflicting CSV settings');
  const limit = size(options.maxInputBytes ?? 256 * 1024 * 1024, 1),
    cellLimit = size(options.maxCells ?? defaultCellLimit, 1);
  let skipLines = records(parser.skipLines),
    skipRows = records(parser.skipRows);
  const maxRows = records(parser.maxRows) || Infinity;
  const decode = csvDecoder(parser.encoding, consume);
  const encoder = new TextEncoder();
  let bytes = 0,
    cells = 0,
    columnCount: number | undefined,
    first = true,
    pendingCR = false;
  let field = '',
    fields: string[] = [],
    quoted = false,
    onlySpace = true,
    afterQuote: 'closed' | 'padding' | undefined,
    escaped = false,
    ignored = false,
    started = false;
  let needHeaders = headers === true || typeof headers === 'function' || renameHeaders;
  if (Array.isArray(headers)) columnCount = headers.length;
  const malformed = () => {
    throw new SyntaxError('Malformed CSV record');
  };
  // A newline after only leading whitespace represents a row with no
  // fields. A delimiter in the same position starts with an empty field.
  function atRecordStart() {
    return !fields.length && onlySpace && !afterQuote;
  }
  function finishField(endOfRecord = false) {
    if (fields.length >= MAX_COLUMNS || ++cells > cellLimit)
      throw new RangeError('CSV field limit exceeded');
    if (trim || ltrim) field = field.trimStart();
    if (trim || rtrim) field = field.trimEnd();
    if (!atRecordStart()) fields.push(field);
    else if (!endOfRecord) fields.push('');
    field = '';
    onlySpace = true;
    afterQuote = undefined;
  }
  function record() {
    finishField(true);
    const values = fields;
    fields = [];
    started = false;
    if (ignoreEmpty && values.every((v) => !v.trim())) return;
    // fast-csv skips parsed records, excluding comments and ignored empty rows.
    // Skipped fields are still subject to the same input limits.
    if (skipLines) {
      skipLines--;
      return;
    }
    if (needHeaders) {
      const names = typeof headers === 'function' ? headers.call(parser, values) : values;
      signal?.throwIfAborted();
      columnCount ??= names.length;
      needHeaders = false;
      return;
    }
    if (skipRows) {
      skipRows--;
      return;
    }
    if (columnCount !== undefined) {
      if (strictColumnHandling && values.length !== columnCount) malformed();
      if (discardUnmappedColumns && values.length > columnCount) values.length = columnCount;
    }
    const mapped = values.map((value, i) => {
      let result;
      if (!map) result = convert(value, dateFormats ?? undefined);
      else {
        result = map(value, i, values);
        signal?.throwIfAborted();
      }
      // The input limits bound a field. This one is for the text a cell keeps.
      if (typeof result === 'string' && result.length > 32767)
        throw new RangeError('CSV cell text limit exceeded');
      return result;
    });
    // Blank lines below a full sheet hold nothing. Anything else fails in addRow.
    if (sheet.rowCount >= MAX_ROWS && mapped.every((value) => (value ?? '') === '')) return;
    sheet.addRow(mapped);
  }
  function consume(text: string): boolean {
    for (let i = 0; i < text.length; i++) {
      const c = text[i]!;
      if (first) {
        first = false;
        if (c === '\ufeff') continue;
      }
      if (pendingCR) {
        pendingCR = false;
        if (c === '\n') continue;
      }
      const newline = c === '\r' || c === '\n';
      if (ignored) {
        if (newline) {
          ignored = false;
          pendingCR = c === '\r';
        }
        continue;
      }
      if (!started && c === comment) {
        ignored = true;
        continue;
      }
      started = true;
      if (quoted) {
        if (escaped) {
          if (c !== quote && c !== escape) field += escape;
          field += c;
          escaped = false;
        } else if (c === quote) {
          quoted = false;
          afterQuote = 'closed';
        } else if (c === escape) escaped = true;
        else field += c;
      } else if (newline) {
        record();
        pendingCR = c === '\r';
        if (sheet.rowCount >= maxRows) return true;
      } else if (c === delimiter) finishField();
      else if (afterQuote) {
        if (afterQuote === 'closed' && c === quote && quote === escape) {
          quoted = true;
          afterQuote = undefined;
          field += c;
        } else if (/\s/u.test(c)) afterQuote = 'padding';
        else malformed();
      } else if (c === quote && onlySpace) {
        // Discard the leading space only after confirming a quoted field.
        field = '';
        quoted = true;
      } else {
        if (onlySpace && !/\s/u.test(c)) onlySpace = false;
        field += c;
      }
    }
    return false;
  }
  signal?.throwIfAborted();
  const chunks = sourceChunks(open(), (iterator) =>
    signal ? nextChunk(iterator, signal) : iterator.next(),
  );
  for await (const input of chunks) {
    signal?.throwIfAborted();
    const chunk = typeof input === 'string' ? input : byteChunk(input);
    if (chunk === undefined) throw new TypeError('Expected CSV bytes or text');
    if (chunk.length > limit - bytes) throw new RangeError('CSV byte limit exceeded');
    bytes += typeof chunk === 'string' ? encoder.encode(chunk).length : chunk.byteLength;
    if (bytes > limit) throw new RangeError('CSV byte limit exceeded');
    if (typeof chunk === 'string') {
      if (decode() || consume(chunk)) return;
    } else if (decode(chunk)) return;
  }
  signal?.throwIfAborted();
  if (decode()) return;
  if (quoted || escaped) malformed();
  if (started && !atRecordStart()) record();
}
