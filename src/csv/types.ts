import type { CellValue } from '../core/value.js';
import type { Worksheet } from '../core/worksheet.js';
import type { ByteSink } from '../platform/streams.js';

type Headers = readonly (string | undefined)[];
export interface FastCsvParserOptionsArgs {
  delimiter?: string;
  quote?: string | null;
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
type QuoteColumns = boolean | readonly boolean[] | Readonly<Record<string, boolean>>;
type RecordValues = readonly unknown[] | Readonly<Record<string, unknown>>;
type Transform =
  | ((row: unknown[]) => RecordValues | Promise<RecordValues>)
  | ((row: unknown[], done: (error: Error | null, result?: RecordValues) => void) => void);
export interface FastCsvFormatterOptionsArgs {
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
}
export interface CsvReadOptions {
  dateFormats?: readonly string[];
  map?: (value: string, index: number) => CellValue | undefined;
  sheetName?: string;
  parserOptions?: FastCsvParserOptionsArgs;
  signal?: AbortSignal;
  maxInputBytes?: number;
  maxCells?: number;
}
export interface CsvWriteOptions {
  dateFormat?: string;
  dateUTC?: boolean;
  sheetName?: string;
  sheetId?: number;
  encoding?: string;
  map?: (value: CellValue, index: number) => unknown;
  includeEmptyRows?: boolean;
  formatterOptions?: FastCsvFormatterOptionsArgs;
  escapeFormulas?: boolean;
}
export interface Csv {
  readFile(path: string, options?: CsvReadOptions): Promise<Worksheet>;
  read(stream: AsyncIterable<Uint8Array | string>, options?: CsvReadOptions): Promise<Worksheet>;
  /** @deprecated ExcelJS 4.4.0 throws here. Use read instead. */
  createInputStream(options?: CsvReadOptions): never;
  writeBuffer(options?: CsvWriteOptions): Promise<Uint8Array>;
  writeFile(path: string, options?: CsvWriteOptions): Promise<void>;
  write(stream: ByteSink, options?: CsvWriteOptions): Promise<void>;
}
