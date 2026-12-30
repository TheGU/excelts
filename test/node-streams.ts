// A direction erased to the base Stream type is checked by the adapter.
// Keep concrete misuses visible to TypeScript.
import type { Readable, Writable } from 'node:stream';
import { stream, type Workbook } from '@thegu/excelts';

declare const book: Workbook;
declare const legacySource: import('node:stream').Stream & { readable: boolean };
void book.xlsx.read(legacySource);
void book.csv.read(legacySource);
void book.xlsx.parseWorkbook(legacySource);
void book.xlsx.parseRels(legacySource);
void book.xlsx.parseSharedStrings(legacySource);
// @ts-expect-error A legacy source alone is not writable.
void book.xlsx.write(legacySource);
declare const input: Readable;
declare const output: Writable;
const legacySheet = new stream.xlsx.WorksheetReader({
  workbook: book,
  id: 1,
  iterator: legacySource,
});
const forwardedSource: typeof legacySource = legacySheet.iterator;
void forwardedSource;
// @ts-expect-error A Writable alone cannot supply worksheet XML.
new stream.xlsx.WorksheetReader({ workbook: book, id: 2, entry: output, options: {} });
// @ts-expect-error A Writable alone cannot provide workbook bytes.
void book.xlsx.read(output);
// @ts-expect-error A writable stream alone cannot provide XML.
void book.xlsx.parseRels(output);
// @ts-expect-error A Readable alone cannot accept an XLSX archive.
void book.xlsx.write(input);
// @ts-expect-error A Writable alone cannot provide CSV text.
void book.csv.read(output);
// @ts-expect-error A Readable alone cannot accept CSV bytes.
void book.csv.write(input);

// Callers with Node declarations can forward the standard encoding union.
declare const sheetStream: import('@thegu/excelts').stream.xlsx.WorksheetStream;
sheetStream.pipe(output);
sheetStream.unpipe(output);
// @ts-expect-error A worksheet pipe needs a writable destination.
sheetStream.pipe(input);
declare const label: BufferEncoding;
const completed: Promise<boolean> = sheetStream.write('PHJvdyByPSI0Ii8+', label);
void completed;
sheetStream.end('', label);

declare const writer: import('@thegu/excelts').stream.xlsx.WorkbookWriter;
const first = (bytes: Uint8Array) => Buffer.from(bytes).readUInt8();
writer.stream.prependListener?.('data', first);
writer.stream.removeListener('data', first);
writer.stream.pipe?.(output);
