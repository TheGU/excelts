import { readableInput, type DocumentInput } from '../platform/streams.js';
import { adapt } from '../promise.js';
import type { WorkbookBase } from '../workbook.js';
import { Worksheet, type WorksheetState } from '../core/worksheet.js';
import { Range } from '../core/dimensions.js';
import { Range as Rectangle } from '../core/range.js';
import type { CellStyle } from '../core/style.js';
import type { Row } from '../core/row.js';
import { spreadsheet, decodeText } from '../xlsx/xml.js';
import {
  Budget,
  invalid,
  optional,
  streamingDefaults,
  type XlsxReadLimits,
} from '../xlsx/reader/budget.js';
import type { SharedString } from '../xlsx/reader/values.js';
import { streamStyleTable } from '../xlsx/reader/styles.js';
import { rowDecoder } from '../xlsx/reader/sheet.js';
import { partBytes, xmlEvents } from '../xlsx/reader/xml.js';
import { StreamEvents, initializeEvents, installEvents } from './reader-events.js';

export interface WorkbookStreamReaderOptions {
  worksheets?: 'emit' | 'ignore';
  sharedStrings?: 'cache' | 'emit' | 'ignore';
  styles?: 'cache' | 'ignore';
  hyperlinks?: 'cache' | 'emit' | 'ignore';
  entries?: 'emit' | 'ignore';
  limits?: Partial<XlsxReadLimits>;
  signal?: AbortSignal;
}
type WorksheetInput = DocumentInput<string | Uint8Array>;
type ArchiveEntry = AsyncGenerator<Uint8Array>;
export interface WorksheetReaderOptions<
  Source extends WorksheetInput = WorksheetInput,
  Owner extends WorkbookBase = WorkbookBase,
> {
  workbook: Owner;
  id: number;
  entry: Source;
  options: WorkbookStreamReaderOptions;
}
// ExcelJS declares entry but its runtime constructor receives iterator.
type IteratorOptions<Source extends WorksheetInput, Owner extends WorkbookBase> = Pick<
  WorksheetReaderOptions<Source, Owner>,
  'workbook' | 'id'
> & {
  iterator: Source;
  options?: WorkbookStreamReaderOptions;
};
type SheetLink = { ref: string; rId?: string; location?: string };
type Event = { eventType: 'row'; value: Row } | { eventType: 'hyperlink'; value: SheetLink };
type SheetEvents = { row: Row; hyperlink: SheetLink; finished: void; error: unknown };
type Context = {
  budget: Budget;
  styles: readonly CellStyle[];
  strings: readonly SharedString[];
  /** Of the file that holds this sheet. The owner may have moved on to the next one. */
  properties: WorkbookBase['properties'];
  name: string;
  state: WorksheetState;
  dynamicCells: ReadonlySet<number> | undefined;
};

// A standalone worksheet has no ZIP directory from which to load strings.
// A streaming owner may already have the table. A writer's string registry
// is not an array and cannot resolve references for a reader.
function directStrings(owner: WorkbookBase): readonly SharedString[] | undefined {
  if (!('sharedStrings' in owner)) return undefined;
  const table = owner.sharedStrings;
  return Array.isArray(table) ? table : undefined;
}

export interface WorksheetReader<
  Source extends WorksheetInput = WorksheetInput,
  Owner extends WorkbookBase = WorkbookBase,
> extends StreamEvents<SheetEvents> {}
export class WorksheetReader<
  Source extends WorksheetInput = WorksheetInput,
  Owner extends WorkbookBase = WorkbookBase,
> extends Worksheet<Owner> {
  readonly #extent = new Range();
  readonly #options: WorkbookStreamReaderOptions;
  readonly #source: Source;
  readonly #input:
    | { context: Context; chunks: ArchiveEntry }
    | { context?: undefined; chunks: AsyncIterable<string | Uint8Array>; defaultRows: boolean };
  #budget?: Budget;
  #links?: Record<string, SheetLink>;
  readonly #masters = new Map<string, { formula: string; row: number; col: number }>();
  /** @internal */
  override formulaSource(address: string) {
    return this.#masters.get(address) ?? super.formulaSource(address);
  }
  #started = false;
  /** Settles when the consumer that started this sheet has finished with it. */
  #consumed?: Promise<void>;
  constructor(options: WorksheetReaderOptions<Source, Owner>);
  constructor(options: IteratorOptions<Source, Owner>);
  /** @internal */
  constructor(options: WorksheetReaderOptions<Source & ArchiveEntry, Owner>, context: Context);
  constructor(
    ...args:
      | [input: WorksheetReaderOptions<Source, Owner> | IteratorOptions<Source, Owner>]
      | [input: WorksheetReaderOptions<Source & ArchiveEntry, Owner>, context: Context]
  ) {
    const [input, context] = args;
    const { workbook, id, options = {} } = input;
    const runtimeInput = 'iterator' in input;
    const entry = runtimeInput ? input.iterator : input.entry;
    super(workbook, id, context?.name ?? 'Sheet' + id);
    initializeEvents(this);
    this.state = context?.state ?? 'visible';
    this.#options = options;
    this.#source = entry;
    // Archive chunks have already passed the ZIP byte limits. Only direct
    // sources need the standalone XML adapter and its three byte budgets.
    if (args.length === 2) this.#input = { context: args[1], chunks: args[0].entry };
    else {
      const chunks = readableInput<string | Uint8Array>(entry);
      if (typeof chunks[Symbol.asyncIterator] !== 'function')
        throw new TypeError('Expected a readable stream of worksheet XML');
      // Only the declared entry alias defaults to rows. For the runtime
      // iterator spelling ExcelJS requires worksheets: 'emit'.
      this.#input = { chunks, defaultRows: !runtimeInput };
    }
  }
  override destroy(): never {
    throw new Error('Invalid Operation: destroy');
  }
  get iterator() {
    return this.#source;
  }
  get options() {
    return this.#options;
  }
  get hyperlinks() {
    return this.#links;
  }
  override get dimensions() {
    return this.#extent;
  }
  async *parse(): AsyncGenerator<Event[]> {
    if (this.#started) throw new Error('Worksheet stream is no longer available');
    this.#started = true;
    let resolve!: () => void, reject!: (error: unknown) => void;
    this.#consumed = new Promise<void>((...settle) => ([resolve, reject] = settle));
    // The consumer gets the same error. Only a workbook reader waits here too.
    this.#consumed.catch(() => {});
    // The clock of a workbook reader stands still until its caller reads the sheet.
    const shared = this.#input.context?.budget;
    shared?.resume();
    try {
      yield* this.#events();
    } catch (error) {
      reject(error);
      throw error;
    } finally {
      shared?.pause();
      resolve();
    }
  }
  async *#events(): AsyncGenerator<Event[]> {
    const options = this.#options;
    const { context, chunks } = this.#input;
    const budget = context?.budget ?? new Budget(options, streamingDefaults);
    this.#budget = budget;
    budget.checkpoint();
    const { worksheets, hyperlinks } = options;
    const rows =
      worksheets === 'emit' || (worksheets === undefined && !context && this.#input.defaultRows);
    const cache: Record<string, SheetLink> | undefined =
      hyperlinks === 'cache' ? Object.create(null) : undefined;
    if (cache) this.#links = cache;
    const links = hyperlinks === 'emit' || cache !== undefined;
    if (!rows && !links) {
      this.closeRows();
      return;
    }
    const source = context ? chunks : partBytes(chunks, budget);
    const strings = context ? context.strings : rows ? directStrings(this.workbook) : undefined;
    // A WorkbookReader has already selected a style policy. Its empty view
    // means it did not cache styles, even if this sheet asks for them.
    const cached =
      !context && rows && 'styles' in this.workbook
        ? streamStyleTable(this.workbook.styles)
        : undefined;
    const useStyles = cached === undefined ? options.styles === 'cache' : cached.length > 0;
    const decoder = rowDecoder(this, {
      budget,
      styles: context?.styles ?? cached ?? [],
      sharedMaster: (address, master) => this.#masters.set(address, master),
      dynamicCells: context?.dynamicCells,
      strings: strings ?? [],
      ignoreStyles: !useStyles,
      inheritRowStyle: useStyles,
      indexes: context
        ? options.sharedStrings === 'ignore' || options.sharedStrings === 'emit'
        : strings === undefined,
      date1904: (context?.properties ?? this.workbook.properties).date1904,
    });
    let data = false;
    const batches = xmlEvents<Event>(
      source,
      budget,
      'worksheet',
      spreadsheet,
      (emit) => (node, parent, section) => {
        if (section.uri !== spreadsheet) return true;
        if (section.name === 'cols') {
          if (node === section) {
            decoder.columns(node, rows);
            return true;
          }
          return false;
        }
        if (section.name === 'sheetData') {
          if (node === section) {
            if (data || node.children.length) invalid();
            data = true;
            return true;
          }
          if (node.uri !== spreadsheet) return true;
          if (node.name === 'c' && parent.name === 'row') budget.take('maxCells');
          if (parent === section) {
            if (node.name !== 'row') return true;
            if (data) invalid();
            budget.take('maxRows');
            if (!rows) return true;
            const row = decoder.row(node);
            this.#extent.expandRow(row);
            this.releaseThrough(row.number);
            emit({ eventType: 'row', value: row });
            return true;
          }
          // In a link-only scan, release discarded cells and descendants
          // immediately rather than retaining their XML until the row ends.
          return !rows;
        }
        if (
          section.name === 'hyperlinks' &&
          parent === section &&
          node.name === 'hyperlink' &&
          links
        ) {
          budget.take('maxRelationships');
          const { ref = '', location, 'r:id': rId } = node.attrs;
          // Accept at most two $XFD$1048576 endpoints. Keep the original
          // ref as a single link, even when it covers the entire grid.
          if (ref.length > 25 || !optional(() => Rectangle.parse(ref))) return true;
          const value: SheetLink = { ref };
          if (rId) value.rId = rId;
          if (location) value.location = decodeText(location);
          if (!rId && !location) return true;
          if (hyperlinks === 'emit') emit({ eventType: 'hyperlink', value });
          else if (cache) cache[ref] = value;
        }
        return true;
      },
    );
    try {
      for await (const events of batches) {
        budget.checkpoint();
        yield* budget.lend(events);
      }
      if (!data) invalid();
    } finally {
      this.closeRows();
    }
  }
  async *[Symbol.asyncIterator](): AsyncGenerator<Row> {
    for await (const batch of this.parse())
      for (const event of batch)
        if (event.eventType === 'row') {
          const budget = this.#budget!;
          // The caller holds one row at a time, not the whole batch.
          budget.resume();
          budget.checkpoint();
          budget.pause();
          yield event.value;
        }
  }
  read(): Promise<void> {
    const first = !this.#started;
    const reading = this.#read();
    // Its outcome includes listener failures and any error listener.
    if (first) this.#consumed = reading;
    return adapt(reading);
  }
  /** @internal Read this sheet, or wait for the listener that already does. */
  async finish(): Promise<void> {
    const consumed = this.#consumed;
    if (!consumed) return this.read();
    const { context, chunks } = this.#input;
    if (!context) return consumed;
    try {
      // A listener can abandon its iterator, which then never settles.
      await context.budget.wait(() => consumed);
    } finally {
      await chunks.return(undefined);
    }
  }
  async #read(): Promise<void> {
    try {
      for await (const batch of this.parse())
        for (const event of batch) {
          this.#budget?.checkpoint();
          if (event.eventType === 'row') this.emit('row', event.value);
          else this.emit('hyperlink', event.value);
        }
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }
}

installEvents(WorksheetReader.prototype);
