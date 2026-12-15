import { fileSource, saveFile } from '#file';
import type { Workbook } from '../workbook.js';
import { Worksheet } from '../core/worksheet.js';
import { writeBytes } from '../platform/streams.js';
import { readCsv } from './read.js';
import { writeCsv } from './write.js';
import type { Csv, CsvReadOptions, CsvWriteOptions } from './types.js';

export function csvAdapter(book: Workbook, attach: (sheet: Worksheet) => void): Csv {
  async function read(source: AsyncIterable<string | Uint8Array>, options: CsvReadOptions = {}) {
    const id = book.nextId;
    const sheet = new Worksheet(book, id, options.sheetName ?? 'sheet' + id);
    await readCsv(source, sheet, options);
    options.signal?.throwIfAborted();
    attach(sheet);
    return sheet;
  }
  function writeBuffer(options: CsvWriteOptions = {}) {
    return writeCsv(book.getWorksheet(options.sheetName ?? options.sheetId), options);
  }
  return {
    read,
    async readFile(path, options) {
      // Open the file only once parser settings and the target sheet are validated.
      async function* input() {
        yield* fileSource(path);
      }
      return read(input(), options);
    },
    createInputStream() {
      throw new Error('CSV#createInputStream is deprecated. Use csv.read instead.');
    },
    writeBuffer,
    async writeFile(path, options) {
      await saveFile(path, await writeBuffer(options));
    },
    async write(stream, options) {
      await writeBytes(stream, await writeBuffer(options));
    },
  };
}
