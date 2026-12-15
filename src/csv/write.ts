import type { Worksheet } from '../core/worksheet.js';
import type { CellValue } from '../core/value.js';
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

export async function writeCsv(
  sheet: Worksheet | undefined,
  options: CsvWriteOptions,
): Promise<Uint8Array> {
  const formatter = options.formatterOptions ?? {};
  if (options.encoding && !/^utf-?8$/i.test(options.encoding))
    throw new RangeError('CSV output requires UTF-8');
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
  const rows = sheet?.allocatedRows().filter((row) => row.hasValues) ?? [];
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
  let previous = 0;
  const transform = formatter.transform;
  for (const row of rows) {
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
