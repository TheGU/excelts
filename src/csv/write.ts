import type { Worksheet } from '../core/worksheet.js';
import {
  JsonValue,
  readValue,
  type CellFormulaValue,
  type CellValue,
  type StoredCellValue,
} from '../core/value.js';
import { valueRows } from '../core/value-rows.js';
import { formatCsvDate } from './dates.js';
import type { CsvWriteOptions, RowTransformFunction, TransformResult } from './types.js';

function convert(
  value: CellValue | StoredCellValue,
  dateFormat?: string,
  dateUTC?: boolean,
): unknown {
  if (value === null || typeof value !== 'object') return value;
  if (value instanceof Date) return formatCsvDate(value, dateFormat, dateUTC);
  if (value instanceof JsonValue) return convert(readValue(value), dateFormat, dateUTC);
  if ('error' in value) return value.error;
  // ExcelJS writes rich text as JSON. A CSV field holds the text of the cell.
  if ('richText' in value) return value.richText.map((run) => run.text).join('');
  if ('hyperlink' in value) return value.hyperlink;
  if ('formula' in value || 'sharedFormula' in value)
    return convert((value as CellFormulaValue).result ?? null, dateFormat, dateUTC);
  // The ExcelJS default mapping prefers these fields of a JSON value.
  const { text, result } = value as { text?: unknown; result?: unknown };
  return text || result || JSON.stringify(value);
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

function* mappedRows(
  sheet: Worksheet | undefined,
  options: CsvWriteOptions,
  headerLines: number,
): Generator<unknown[]> {
  // Callbacks may edit the options for the next write. The merge budget
  // and the emitted fields must use the same format for this write.
  const { dateFormat, dateUTC, map, includeEmptyRows = true } = options;
  let bytes = options.maxMergedBytes ?? 256 * 1024 * 1024;
  if (!Number.isSafeInteger(bytes) || bytes < 0) throw new RangeError('Invalid CSV merge limit');
  const encoder = new TextEncoder();
  const rows = valueRows(sheet, 'snapshot', options.maxMergedCells, (value, repetitions) => {
    bytes -= repetitions * encoder.encode(String(convert(value, dateFormat, dateUTC) ?? '')).length;
    if (bytes < 0) throw new RangeError('CSV merged byte limit exceeded');
  });
  // A header added from a list or from transformed records takes the first
  // line. Without one, keep every blank row so data returns to its own row.
  // ExcelJS loses one blank row before the first data row in both cases.
  let previous = headerLines;
  for (const row of rows) {
    if (!row.values.length) continue;
    if (includeEmptyRows) for (let n = previous + 1; n < row.number; n++) yield [];
    previous = row.number;
    const values = row.values.slice(1);
    yield map
      ? (values as StoredCellValue[]).map(readValue).map(map)
      : values.map((value) => convert(value ?? null, dateFormat, dateUTC));
  }
}

export async function writeCsv(
  sheet: Worksheet | undefined,
  options: CsvWriteOptions,
): Promise<Uint8Array> {
  const { formatterOptions, escapeFormulas } = options;
  const {
    delimiter: delimiterSetting,
    rowDelimiter: rowSetting,
    quoteColumns: columnQuoting,
    quoteHeaders: headerQuoting,
    quote: quoteSetting,
    escape: escapeSetting,
    headers: headerSetting,
    writeHeaders: showHeaders,
    objectMode,
    transform,
    alwaysWriteHeaders,
    writeBOM,
    includeEndRowDelimiter,
  } = formatterOptions ?? {};
  // null means unset. Other values are read for truth, as fast-csv does.
  const delimiter = delimiterSetting ?? ',';
  const rowDelimiter = rowSetting ?? '\n';
  const quoteColumns = columnQuoting ?? false;
  const quoteHeaders = headerQuoting ?? quoteColumns;
  const quote = quoteSetting === false ? '' : typeof quoteSetting === 'string' ? quoteSetting : '"';
  const escape = typeof escapeSetting === 'string' ? escapeSetting : quote;
  if (
    typeof delimiter !== 'string' ||
    !delimiter ||
    delimiter === quote ||
    typeof rowDelimiter !== 'string' ||
    !rowDelimiter
  )
    throw new RangeError('Invalid CSV output settings');
  let headers: readonly string[] | undefined = Array.isArray(headerSetting)
    ? headerSetting
    : undefined;
  const writeHeaders = Boolean(headerSetting) && Boolean(showHeaders ?? true);
  const addedHeader = writeHeaders && (headers !== undefined || transform !== undefined);
  const lines: string[] = [];
  let headerWritten = false;
  // ExcelJS quotes pipes and each individual character of the record separator.
  const special = new Set([...delimiter, '|', '\r', '\n', ...rowDelimiter]);
  function needsQuotes(field: string) {
    if (field.includes(quote)) return true;
    for (const char of field) if (special.has(char)) return true;
    return false;
  }
  function emit(values: readonly unknown[], header = false) {
    const forced = header ? quoteHeaders : quoteColumns;
    // Sparse holes are skipped even when all present values are force-quoted.
    const line = values.map((raw, i) => {
      let field = String(raw ?? '').replaceAll('\0', '');
      if (escapeFormulas && typeof raw === 'string' && /^[=+@\-\t\r]/.test(field))
        field = "'" + field;
      const key = headers?.[i];
      const force =
        typeof forced === 'boolean'
          ? forced
          : Array.isArray(forced)
            ? forced[i]
            : forced &&
              key !== undefined &&
              Object.hasOwn(forced, key) &&
              (forced as Record<string, boolean>)[key];
      if (quote && (force || needsQuotes(field)))
        return quote + field.replaceAll(quote, () => escape + quote) + quote;
      return field;
    });
    headerWritten ||= header;
    lines.push(line.join(delimiter));
  }
  function record(result: TransformResult) {
    // fast-csv drops any falsy result, so a transform can act as a filter.
    if (!result) return;
    let fields: readonly unknown[];
    if (Array.isArray(result)) {
      // A blank row names no columns. Infer headers from the first filled one.
      if (!result.length && !headers) return emit(result);
      if (isPairs(result)) {
        // ExcelJS uses the pair labels for inference and the pair order for values.
        headers ??= result.map(([key]) => key);
        fields = headers.map((_, i) => result[i]?.[1]);
      } else {
        if (!headers) {
          headers = result.map((value) => String(value ?? ''));
          if (writeHeaders) return emit(headers, true);
        }
        fields = writeHeaders ? headers.map((_, i) => result[i]) : result;
      }
    } else {
      if (typeof result !== 'object') throw new TypeError('Invalid CSV transform result');
      const obj = result as Readonly<Record<string, unknown>>;
      headers ??= Object.keys(obj);
      fields = headers.map((key) => (Object.hasOwn(obj, key) ? obj[key] : undefined));
    }
    if (!headerWritten && writeHeaders) emit(headers, true);
    emit(fields);
  }
  let receivedRow = false;
  for (const data of mappedRows(sheet, options, addedHeader ? 1 : 0)) {
    receivedRow = true;
    if (objectMode === false)
      throw Object.assign(new TypeError('CSV formatting requires object mode for row arrays'), {
        code: 'ERR_INVALID_ARG_TYPE',
      });
    record(transform ? await transformRow(data, transform) : data);
  }
  if (!lines.length && alwaysWriteHeaders) {
    if (!headers) throw new Error('CSV alwaysWriteHeaders requires headers');
    emit(headers, true);
  }
  // The BOM is tied to the first input row, even if a transform discards it.
  const text =
    (writeBOM && receivedRow ? '\ufeff' : '') +
    lines.join(rowDelimiter) +
    (includeEndRowDelimiter ? rowDelimiter : '');
  return new TextEncoder().encode(text);
}
