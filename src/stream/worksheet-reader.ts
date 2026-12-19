import { internalLink } from '../core/hyperlink.js';
import { adapt } from '../promise.js';
import type { Workbook } from '../workbook.js';
import { Worksheet, type WorksheetState } from '../core/worksheet.js';
import { Range } from '../core/dimensions.js';
import { parseAddress } from '../core/address.js';
import type { CellStyle } from '../core/style.js';
import type { Row } from '../core/row.js';
import { spreadsheet, decodeText } from '../xlsx/xml.js';
import { Budget, invalid, type XlsxReadLimits } from '../xlsx/reader/budget.js';
import type { SharedString } from '../xlsx/reader/values.js';
import { rowDecoder } from '../xlsx/reader/sheet.js';
import { xmlEvents } from '../xlsx/reader/xml.js';
import { Listeners } from './reader-events.js';

export interface WorkbookStreamReaderOptions {
  worksheets?: 'emit' | 'ignore';
  sharedStrings?: 'cache' | 'emit' | 'ignore';
  styles?: 'cache' | 'ignore';
  hyperlinks?: 'cache' | 'emit' | 'ignore';
  entries?: 'emit' | 'ignore';
  limits?: Partial<XlsxReadLimits>;
  signal?: AbortSignal;
}
export interface WorksheetReaderOptions {
  workbook: Workbook;
  id: number;
  entry: AsyncIterable<Uint8Array>;
  options: WorkbookStreamReaderOptions;
}
type SheetLink = { ref: string; rId?: string; location?: string };
type Event = { eventType: 'row'; value: Row } | { eventType: 'hyperlink'; value: SheetLink };
type SheetEvents = { row: Row; hyperlink: SheetLink; finished: void; error: unknown };
type Context = {
  budget: Budget;
  styles: readonly CellStyle[];
  strings: readonly SharedString[];
  name: string;
  state: WorksheetState;
};

async function* standalone(source: AsyncIterable<Uint8Array>, budget: Budget) {
  let size = 0;
  const iterator = source[Symbol.asyncIterator]();
  try {
    while (true) {
      const item = await budget.next(iterator);
      if (item.done) return;
      if (!(item.value instanceof Uint8Array)) throw new TypeError('Expected byte stream');
      size += item.value.length;
      budget.check('maxInputBytes', size);
      budget.check('maxEntryBytes', size);
      budget.take('maxExpandedBytes', item.value.length);
      yield item.value;
    }
  } finally {
    void iterator.return?.().catch(() => {});
  }
}
export class WorksheetReader extends Worksheet {
  readonly #events = new Listeners<SheetEvents>();
  readonly #extent = new Range();
  readonly #options: WorkbookStreamReaderOptions;
  readonly #source: AsyncIterable<Uint8Array>;
  readonly #context: Context | undefined;
  readonly #links: Record<string, SheetLink> = Object.create(null);
  readonly #masters = new Map<string, { formula: string; row: number; col: number }>();
  /** @internal */
  override formulaSource(address: string) {
    return this.#masters.get(address) ?? super.formulaSource(address);
  }
  #started = false;
  #expired = false;
  constructor(options: WorksheetReaderOptions);
  /** @internal */
  constructor(options: WorksheetReaderOptions, context: Context);
  constructor({ workbook, id, entry, options }: WorksheetReaderOptions, context?: Context) {
    super(workbook, id, context?.name ?? 'Sheet' + id);
    this.state = context?.state ?? 'visible';
    this.#options = options;
    this.#source = entry;
    this.#context = context;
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
  on<K extends keyof SheetEvents>(event: K, listener: (value: SheetEvents[K]) => void) {
    this.#events.add(event, listener);
    return this;
  }
  once<K extends keyof SheetEvents>(event: K, listener: (value: SheetEvents[K]) => void) {
    this.#events.add(event, listener, true);
    return this;
  }
  off<K extends keyof SheetEvents>(event: K, listener: (value: SheetEvents[K]) => void) {
    this.#events.off(event, listener);
    return this;
  }
  /** @internal */
  expire() {
    this.#expired = true;
  }
  async *parse(): AsyncGenerator<Event[]> {
    if (this.#started || this.#expired) throw new Error('Worksheet stream is no longer available');
    this.#started = true;
    const options = this.#options;
    const budget = this.#context?.budget ?? new Budget(options);
    const source = this.#context ? this.#source : standalone(this.#source, budget);
    const decoder = rowDecoder(this, {
      budget,
      styles: this.#context?.styles ?? [],
      sharedMaster: (address, master) => this.#masters.set(address, master),
      strings: this.#context?.strings ?? [],
      ignoreStyles: options.styles !== 'cache',
      indexes: options.sharedStrings === 'ignore' || options.sharedStrings === 'emit',
      date1904: this.workbook.properties.date1904,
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
            decoder.columns(node);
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
          if (node.uri !== spreadsheet || parent.uri !== spreadsheet) invalid('UNSUPPORTED');
          if (node.name === 'c' && parent.name === 'row') budget.take('maxCells');
          if (parent === section) {
            if (node.name !== 'row' || data) invalid();
            budget.take('maxRows');
            const row = decoder.row(node);
            this.#extent.expandRow(row);
            this.releaseThrough(row.number);
            emit({ eventType: 'row', value: row });
            return true;
          }
          return false;
        }
        if (
          section.name === 'hyperlinks' &&
          parent === section &&
          node.name === 'hyperlink' &&
          options.hyperlinks &&
          options.hyperlinks !== 'ignore'
        ) {
          budget.take('maxRelationships');
          const ref = node.attrs.ref ?? invalid(),
            rId = node.attrs['r:id'];
          parseAddress(ref);
          const value: SheetLink = { ref };
          if (rId) value.rId = rId;
          if (node.attrs.location !== undefined) {
            value.location = decodeText(node.attrs.location);
            internalLink(value.location);
          }
          if (!rId && !value.location) invalid();
          if (options.hyperlinks === 'emit') emit({ eventType: 'hyperlink', value });
          else this.#links[ref] = value;
        }
        return true;
      },
    );
    try {
      for await (const events of batches) {
        budget.checkpoint();
        yield events;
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
          this.#context?.budget.checkpoint();
          yield event.value;
        }
  }
  read(): Promise<void> {
    return adapt(this.#read());
  }
  async #read(): Promise<void> {
    try {
      for await (const batch of this.parse())
        for (const event of batch) {
          this.#context?.budget.checkpoint();
          this.#events.emit(event.eventType, event.value);
        }
      this.#events.emit('finished', undefined);
    } catch (error) {
      this.#events.emit('error', error);
    }
  }
}
