import type { Workbook, WrittenBytes, WorkbookBase } from '../workbook.js';
import type { CellValue } from '../core/value.js';
import type { Worksheet } from '../core/worksheet.js';
import type { DocumentInput, DocumentOutput } from '../platform/streams.js';

export type HeaderArray = (string | undefined | null)[];
export type HeaderTransformFunction = (headers: HeaderArray) => HeaderArray;
type Headers = Readonly<HeaderArray>;
export interface FastCsvParserOptionsArgs {
  delimiter?: string;
  /** Set false or null to treat quote characters as ordinary data. */
  quote?: string | false | null;
  escape?: string;
  headers?: boolean | Headers | ((headers: string[]) => Headers);
  renameHeaders?: boolean;
  ignoreEmpty?: boolean;
  comment?: string;
  strictColumnHandling?: boolean;
  discardUnmappedColumns?: boolean;
  trim?: boolean;
  ltrim?: boolean;
  rtrim?: boolean;
  encoding?: string;
  maxRows?: number;
  skipLines?: number;
  skipRows?: number;
  objectMode?: boolean;
}
export interface QuoteColumnMap {
  [key: string]: boolean;
}
export type QuoteColumns = boolean | readonly boolean[] | Readonly<QuoteColumnMap>;
export type RowArray = string[];
export interface RowMap {
  [key: string]: unknown;
}
export type RowHashArray = [string, unknown][];
export type Rows = RowArray | RowMap | RowHashArray;

// Mapped worksheet fields may still be numbers, booleans or user-supplied values.
// null, undefined, false and an empty string skip the row.
export type TransformResult = Rows | readonly unknown[] | false | '' | null | undefined;
export type RowTransformCallback = (error?: Error | null, row?: TransformResult) => void;
export type RowTransformFunction = (
  row: unknown[],
  callback: RowTransformCallback,
) => TransformResult | void | Promise<TransformResult | void>;

// The named ExcelJS formatter permits direct calls with either arity. A
// callback-only function cannot safely satisfy its one-argument signature.
type FormatterRow = unknown[] | RowMap;
interface CallableTransform {
  (row: FormatterRow, callback: RowTransformCallback): void;
  (row: FormatterRow): FormatterRow;
}
interface FormatterOptions<Transform> {
  objectMode?: boolean;
  delimiter?: string;
  rowDelimiter?: string;
  quote?: string | boolean;
  escape?: string;
  quoteColumns?: QuoteColumns;
  quoteHeaders?: QuoteColumns;
  headers?: null | boolean | readonly string[];
  includeEndRowDelimiter?: boolean;
  writeBOM?: boolean;
  transform?: Transform;
  alwaysWriteHeaders?: boolean;
  /** Suppress the header record while retaining column keys for transformed rows. */
  writeHeaders?: boolean;
}
export interface FastCsvFormatterOptionsArgs extends FormatterOptions<CallableTransform> {}

export interface CsvReadOptions {
  dateFormats?: readonly string[];
  /** CSV supplies the live zero-based row. Existing consumers may also invoke a mapper directly with two arguments. */
  map?: (value: string, index: number, row?: string[]) => CellValue | undefined;
  sheetName?: string;
  parserOptions?: FastCsvParserOptionsArgs;
  signal?: AbortSignal;
  /** Defaults to 256 MiB. */
  maxInputBytes?: number;
  /** Fields in all records, including skipped ones. Defaults to 5 million. */
  maxCells?: number;
}
export interface CsvWriteOptions {
  dateFormat?: string;
  dateUTC?: boolean;
  sheetName?: string;
  sheetId?: number;
  /** Node file stream label. All CSV output is formatted as UTF-8 bytes. */
  encoding?: string;
  /** CSV supplies the live zero-based row. Existing consumers may also invoke a mapper directly with two arguments. */
  map?: (value: CellValue, index: number, row?: CellValue[]) => unknown;
  includeEmptyRows?: boolean;
  /** Sum of row widths through each last merged follower. Defaults to 5 million. */
  maxMergedCells?: number;
  /** Repeated UTF-8 value bytes before custom mapping and quoting. Defaults to 256 MiB. */
  maxMergedBytes?: number;
  /** Accept callback-only and async transforms when writing mapped worksheet rows. */
  formatterOptions?: FormatterOptions<RowTransformFunction>;
  escapeFormulas?: boolean;
}
export interface Csv<Owner extends WorkbookBase = Workbook> {
  readonly workbook: Owner;
  readonly worksheet: null;
  readFile(path: string, options?: CsvReadOptions): Promise<Worksheet<Owner>>;
  read(
    stream: DocumentInput<Uint8Array | string>,
    options?: CsvReadOptions,
  ): Promise<Worksheet<Owner>>;
  /** @deprecated ExcelJS 4.4.0 throws here. Use read instead. */
  createInputStream(options?: CsvReadOptions): never;
  writeBuffer(options?: CsvWriteOptions): Promise<WrittenBytes>;
  writeFile(path: string, options?: CsvWriteOptions): Promise<void>;
  write(stream: DocumentOutput, options?: CsvWriteOptions): Promise<void>;
}
