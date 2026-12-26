import { promised } from '../promise.js';
import { documentSource, saveFile, outputBytes, validateFileEncoding } from '#file';
import type { WorkbookBase, WrittenBytes } from '../workbook.js';
import type { Worksheet } from '../core/worksheet.js';
import {
  readableInput,
  writeBytes,
  type DocumentInput,
  type DocumentOutput,
} from '../platform/streams.js';
import { refusePassword } from '../xlsx/write-options.js';
import { readCsv } from './read.js';
import { writeCsv } from './write.js';
import type { Csv, CsvReadOptions, CsvWriteOptions } from './types.js';

export function csvAdapter<Owner extends WorkbookBase>(
  book: Owner,
  addSheet: (name?: string) => Worksheet<Owner>,
): Csv<Owner> {
  async function read(
    open: () => AsyncIterable<string | Uint8Array>,
    options?: CsvReadOptions | null,
  ) {
    // ExcelJS takes null for no options.
    options ??= {};
    // As in ExcelJS, the sheet takes its name and tab position before input
    // arrives. Unlike ExcelJS, a failed import removes it again.
    const sheet = addSheet(options.sheetName);
    try {
      await readCsv(open, sheet, options);
      options.signal?.throwIfAborted();
    } catch (error) {
      book.removeWorksheetEx(sheet);
      throw error;
    }
    return sheet;
  }
  async function writeBuffer(options?: CsvWriteOptions | null) {
    options ??= {};
    // CSV has no encryption. Writing plain text in its place would leak the content.
    if ('password' in options) refusePassword(options.password);
    return outputBytes(
      await writeCsv(book.getWorksheet(options.sheetName || options.sheetId), options),
    ) as WrittenBytes;
  }
  const adapter: Csv<Owner> = {
    get workbook() {
      return book;
    },
    get worksheet() {
      return null;
    },
    // Open inputs only after parser settings and the target sheet are validated.
    read: promised((source: DocumentInput<string | Uint8Array>, options?: CsvReadOptions) =>
      read(() => readableInput(source), options),
    ),
    readFile: promised((path: string, options?: CsvReadOptions) =>
      read(() => documentSource(path), options),
    ),
    createInputStream() {
      throw new Error('CSV#createInputStream is deprecated. Use csv.read instead.');
    },
    writeBuffer: promised(writeBuffer),
    writeFile: promised((path: string, options?: CsvWriteOptions) => {
      // ExcelJS passes the label to the file stream, but writes pre-encoded bytes.
      validateFileEncoding(options?.encoding);
      return writeBuffer(options).then((bytes) => saveFile(path, bytes));
    }),
    write: promised((stream: DocumentOutput, options?: CsvWriteOptions) =>
      writeBytes(stream, () => writeBuffer(options)),
    ),
  };
  return Object.defineProperty(adapter, 'workbook', { enumerable: false, configurable: false });
}
