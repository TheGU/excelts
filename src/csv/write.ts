import type { Worksheet } from '../core/worksheet.js';
import { readValue, type CellValue } from '../core/value.js';
import { formatCsvDate } from './dates.js';
import type { CsvWriteOptions, RowTransformFunction, TransformResult } from './types.js';

function convert(value: CellValue, options: CsvWriteOptions): unknown {
  if (value === null || typeof value !== 'object') return value;
  if (value instanceof Date) return formatCsvDate(value, options.dateFormat, options.dateUTC);
  if ('error' in value) return value.error;
  if ('hyperlink' in value) return value.hyperlink;
  if ('formula' in value || 'sharedFormula' in value) return convert(value.result ?? null, options);
  return JSON.stringify(value);
}

async function transformRow(
  row: unknown[],
  transform: RowTransformFunction,
): Promise<TransformResult> {
  if (transform.length < 2)
    return (transform as (row: unknown[]) => TransformResult | Promise<TransformResult>)(row);
  return new Promise((resolve, reject) => {
    const pending = transform(row, (error, result) => (error ? reject(error) : resolve(result)));
    if (pending instanceof Promise) pending.catch(reject);
  });
}

function isPairs(row: readonly unknown[]): row is readonly [string, unknown][] {
  return (
    row.length > 0 &&
    Array.isArray(row[0]) &&
    row.every((pair) => Array.isArray(pair) && pair.length === 2 && typeof pair[0] === 'string')
  );
}

// A merge can span an entire worksheet while only its master exists in memory.
// Project followers onto transient sparse rows, leaving worksheet handles untouched.
function* csvRows(sheet: Worksheet | undefined, options: CsvWriteOptions) {
  let positions = options.maxMergedCells ?? 250_000;
  let bytes = options.maxMergedBytes ?? 16 * 1024 * 1024;
  for (const limit of [positions, bytes]) {
    if (!Number.isSafeInteger(limit) || limit < 0) throw new RangeError('Invalid CSV merge limit');
  }
  if (!sheet) return;
  const encoder = new TextEncoder();
  let followers = 0;
  const spans = sheet.mergedRanges
    .filter((range) => range.count > 1)
    .sort((a, b) => a.top - b.top)
    .map((range) => {
      followers += range.count - 1;
      if (followers > positions) throw new RangeError('CSV merged cell limit exceeded');
      const value = sheet.findCell(range.top, range.left)?.value ?? null;
      bytes -= (range.count - 1) * encoder.encode(String(convert(value, options) ?? '')).length;
      if (bytes < 0) throw new RangeError('CSV merged byte limit exceeded');
      return { range, value };
    });

  const rows = sheet.allocatedRows().filter((row) => row.hasValues);
  const active = new Set<(typeof spans)[number]>();
  let r = 0,
    m = 0,
    number = 0;
  while (active.size || r < rows.length || m < spans.length) {
    number = active.size
      ? number + 1
      : Math.min(rows[r]?.number ?? Infinity, spans[m]?.range.top ?? Infinity);
    while (spans[m]?.range.top === number) active.add(spans[m++]!);
    const values = rows[r]?.number === number ? rows[r++]!.values : [];
    let width = 0;
    for (const span of active) {
      const { range, value } = span;
      // A blank master is a hole. Its followers are explicit nulls for the mapper.
      const first = number === range.top ? range.left + 1 : range.left;
      if (first <= range.right) {
        width = Math.max(width, range.right);
        if (width > positions) throw new RangeError('CSV merged cell limit exceeded');
        for (let col = first; col <= range.right; col++) values[col] = readValue(value);
      }
      if (range.bottom === number) active.delete(span);
    }
    // Include leading delimiters even for a narrow vertical merge far to the right.
    positions -= width;
    if (values.length) yield { number, values };
  }
}

export async function writeCsv(
  sheet: Worksheet | undefined,
  options: CsvWriteOptions,
): Promise<Uint8Array> {
  const formatter = options.formatterOptions ?? {};
  const {
    delimiter = ',',
    rowDelimiter = '\n',
    quoteColumns,
    quoteHeaders = quoteColumns,
  } = formatter;
  for (const setting of [quoteColumns, quoteHeaders]) {
    if (setting === undefined || typeof setting === 'boolean') continue;
    if (
      !setting ||
      typeof setting !== 'object' ||
      Object.values(setting).some((value) => typeof value !== 'boolean')
    )
      throw new TypeError('Invalid CSV quoting options');
  }
  const quote =
    formatter.quote === false ? '' : typeof formatter.quote === 'string' ? formatter.quote : '"';
  const escape = formatter.escape ?? quote;
  if (
    delimiter.length !== 1 ||
    quote.length > 1 ||
    escape.length > 1 ||
    delimiter === quote ||
    !rowDelimiter
  )
    throw new RangeError('Invalid CSV output settings');
  let headers: readonly string[] | undefined = Array.isArray(formatter.headers)
    ? formatter.headers
    : undefined;
  const lines: string[] = [];
  function emit(values: readonly unknown[], header = false) {
    const forced = header ? quoteHeaders : quoteColumns;
    const count = headers?.length ?? values.length;
    const line: string[] = [];
    for (let i = 0; i < count; i++) {
      const raw = values[i];
      let field = String(raw ?? '');
      if (options.escapeFormulas && typeof raw === 'string' && /^[=+@\-\t\r]/.test(raw))
        field = "'" + field;
      const key = headers?.[i] ?? String(i);
      const force =
        typeof forced === 'boolean'
          ? forced
          : Array.isArray(forced)
            ? forced[i]
            : forced && Object.hasOwn(forced, key) && (forced as Record<string, boolean>)[key];
      if (
        quote &&
        (force ||
          field.includes(quote) ||
          field.includes(delimiter) ||
          field.includes(rowDelimiter) ||
          /[\r\n]/.test(field))
      ) {
        field = quote + field.replaceAll(quote, () => escape + quote) + quote;
      }
      line.push(field);
    }
    lines.push(line.join(delimiter));
  }
  let started = false;
  function record(result: TransformResult) {
    if (result == null) return;
    let fields: readonly unknown[];
    let headerRow = false;
    if (Array.isArray(result)) {
      if (isPairs(result)) {
        // ExcelJS uses the pair labels for inference and the pair order for values.
        headers ??= result.map(([key]) => key);
        fields = result.map(([, value]) => value);
      } else {
        fields = result;
        if (!headers && formatter.headers === true) {
          headers = fields.map((value) => String(value ?? ''));
          headerRow = true;
        }
      }
    } else {
      if (typeof result !== 'object') throw new TypeError('Invalid CSV transform result');
      const obj = result as Readonly<Record<string, unknown>>;
      headers ??= Object.keys(obj);
      fields = headers.map((key) => (Object.hasOwn(obj, key) ? obj[key] : undefined));
    }
    if (!started && headers && formatter.headers) emit(headers, true);
    started = true;
    if (!headerRow) emit(fields);
  }
  // ExcelJS counts initial gaps from row 1, then from the last emitted worksheet row.
  let previous = 1;
  const transform = formatter.transform;
  for (const row of csvRows(sheet, options)) {
    if (options.includeEmptyRows !== false)
      for (let n = previous + 1; n < row.number; n++) {
        if (transform) record(await transformRow([], transform));
        else record([]);
      }
    previous = row.number;
    const data = row.values
      .slice(1)
      .map((v, i) => (options.map ? options.map(v ?? null, i) : convert(v ?? null, options)));
    record(transform ? await transformRow(data, transform) : data);
  }
  if (!started && headers && formatter.alwaysWriteHeaders) emit(headers, true);
  const text =
    (formatter.writeBOM && lines.length ? '\ufeff' : '') +
    lines.join(rowDelimiter) +
    (formatter.includeEndRowDelimiter && lines.length ? rowDelimiter : '');
  return new TextEncoder().encode(text);
}
