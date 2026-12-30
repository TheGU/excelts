// Node-only consumer. Keep the portable entry point usable without @types/node.
import {
  captureRejectionSymbol,
  getEventListeners,
  getMaxListeners,
  listenerCount,
  on,
  once,
  setMaxListeners,
} from 'node:events';
import { stream } from '@thegu/excelts';

declare const reader: stream.xlsx.WorkbookReader;
declare const writer: stream.xlsx.WorkbookWriter;
const sheetStream = writer.addWorksheet('Events').stream;
setMaxListeners(15, reader, sheetStream);
const maximum: number = getMaxListeners(reader);
const pending: Promise<unknown[]> = once(reader, 'finished');
const events = on(reader, 'worksheet');
reader.on('worksheet', (sheet) => {
  setMaxListeners(0, sheet);
  const rows = on(sheet, 'row');
  const listeners = getEventListeners(sheet, 'row');
  const count: number = listenerCount(sheet, 'row');
  void [rows, listeners, count];
});
reader.on('hyperlinks', (links) => {
  setMaxListeners(5, links);
  void once(links, 'finished');
});
void [maximum, pending, events];

class CapturingReader extends stream.xlsx.WorkbookReader {
  [captureRejectionSymbol](error: Error, event: string | symbol, ...args: unknown[]) {
    void [this, error, event, args];
  }
}
void new CapturingReader('example.xlsx');
