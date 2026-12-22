import * as Excel from 'exceljs';

const options: Excel.stream.xlsx.WorkbookStreamReaderOptions = {
  sharedStrings: 'emit',
  hyperlinks: 'emit',
  worksheets: 'emit',
};
const reader: Excel.stream.xlsx.WorkbookReader = new Excel.stream.xlsx.WorkbookReader(
  './file.xlsx',
  options,
);

for await (const worksheet of reader) {
  const typedWorksheet: Excel.stream.xlsx.WorksheetReader = worksheet;
  for await (const row of typedWorksheet) {
    const typedRow: Excel.Row = row;
    void typedRow.number;
  }
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

// ExcelJS declares an AsyncIterator, so consume the common next() method.
const parsedEvents = new Excel.stream.xlsx.WorkbookReader('./file.xlsx', options).parse();
while (true) {
  const nextEvent = await parsedEvents.next();
  if (nextEvent.done) break;
  const event: unknown = nextEvent.value;
  if (!isRecord(event) || typeof event.eventType !== 'string') continue;
  switch (event.eventType) {
    case 'shared-strings': {
      const sharedString: unknown = event.value;
      void sharedString;
      break;
    }
    case 'worksheet': {
      const worksheet: unknown = event.value;
      void worksheet;
      break;
    }
    case 'hyperlinks': {
      const hyperlinksReader: unknown = event.value;
      void hyperlinksReader;
      break;
    }
  }
}

// The reference runtime supports events, but its reader declarations omit on().
interface ReaderEventMethods {
  on(event: string, listener: (...values: unknown[]) => void): unknown;
}

function hasReaderEvents(value: unknown): value is ReaderEventMethods {
  return isRecord(value) && typeof value.on === 'function';
}

const eventReader: Excel.stream.xlsx.WorkbookReader = new Excel.stream.xlsx.WorkbookReader(
  './file.xlsx',
  options,
);
const completed: Promise<void> = eventReader.read();
if (hasReaderEvents(eventReader)) {
  eventReader.on('worksheet', (...values) => {
    const worksheet = values[0];
    if (hasReaderEvents(worksheet)) {
      worksheet.on('row', (...rowValues) => {
        const row: unknown = rowValues[0];
        if (isRecord(row)) void row.number;
      });
    }
  });
  eventReader.on('shared-strings', (...values) => {
    const sharedString: unknown = values[0];
    void sharedString;
  });
  eventReader.on('hyperlinks', (...values) => {
    const hyperlinksReader: unknown = values[0];
    void hyperlinksReader;
  });
  eventReader.on('end', () => {});
  eventReader.on('error', (...values) => {
    const error: unknown = values[0];
    void error;
  });
}
await completed;
