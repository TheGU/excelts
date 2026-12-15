import type { Worksheet } from '../core/worksheet.js';
import type { CellValue } from '../core/value.js';
import { formatCsvDate } from './dates.js';
import type { CsvWriteOptions, FastCsvFormatterOptionsArgs } from './types.js';

function convert(value: CellValue, options: CsvWriteOptions): unknown {
  if (value === null || typeof value !== 'object') return value;
  if (value instanceof Date) return formatCsvDate(value, options.dateFormat, options.dateUTC);
  if ('error' in value) return value.error;
  if ('hyperlink' in value) return value.hyperlink;
  if ('formula' in value || 'sharedFormula' in value) return convert(value.result ?? null, options);
  return JSON.stringify(value);
}

type Values = readonly unknown[] | Readonly<Record<string, unknown>>;
async function transformRow(
  row: unknown[],
  transform: FastCsvFormatterOptionsArgs['transform'],
): Promise<Values> {
  if (!transform) return row;
  if (transform.length < 2) return (transform as (row: unknown[]) => Values)(row);
  return new Promise((resolve, reject) =>
    transform(row, (error, result) => (error ? reject(error) : resolve(result ?? []))),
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
  if (headers && (rows.length || formatter.alwaysWriteHeaders)) emit(headers, true);
  let previous = 0;
  for (const row of rows) {
    if (options.includeEmptyRows !== false)
      for (let n = previous + 1; n < row.number; n++) emit([]);
    previous = row.number;
    const data = row.values
      .slice(1)
      .map((v, i) => (options.map ? options.map(v ?? null, i) : convert(v ?? null, options)));
    const transformed = await transformRow(data, formatter.transform);
    let fields: readonly unknown[];
    if (Array.isArray(transformed)) fields = transformed;
    else {
      const obj = transformed as Readonly<Record<string, unknown>>;
      fields = (headers ?? Object.keys(obj)).map((key) => obj[key]);
    }
    if (formatter.headers === true && !headers) {
      headers = fields.map((value) => String(value ?? ''));
      emit(fields, true);
    } else emit(fields);
  }
  const text =
    (formatter.writeBOM && lines.length ? '\ufeff' : '') +
    lines.join(rowDelimiter) +
    (formatter.includeEndRowDelimiter && lines.length ? rowDelimiter : '');
  return new TextEncoder().encode(text);
}
