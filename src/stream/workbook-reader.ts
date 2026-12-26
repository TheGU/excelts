import { streamStyles } from '../xlsx/reader/styles.js';
import { adapt } from '../promise.js';
import type { Tab } from '../xlsx/reader/catalog.js';
import { streamLabels } from '../xlsx/metadata.js';
import type { WorkbookPart } from '../xlsx/reader/parts.js';
import { StreamingWorkbook, Workbook } from '../workbook.js';
import type { WorkbookModel, WorkbookModelInput } from '../workbook-model.js';
import { RelationshipType } from '../core/enums.js';
import { Budget, streamingDefaults } from '../xlsx/reader/budget.js';
import type { Relationships } from '../xlsx/reader/package.js';
import type { SharedString } from '../xlsx/reader/values.js';
import { StreamEvents, initializeEvents, installEvents } from './reader-events.js';
import { readPackage, type StringEvent } from './read-package.js';
import { StagedArchive, type StreamInput } from './staged-archive.js';
import { isBlob } from '../platform/blob-input.js';
import { isWebSource } from '../platform/web-source.js';
import { WorksheetReader, type WorkbookStreamReaderOptions } from './worksheet-reader.js';

type ArchiveSheet = WorksheetReader<AsyncIterable<Uint8Array>, WorkbookReader>;
type Link = { type: RelationshipType; rId: string; target: string; targetMode: 'External' };
type LinkEvents = { hyperlink: Link; finished: void; error: unknown };
// The text of an object says nothing, and that of a buffer is the whole file.
function describe(input: unknown) {
  return Object(input) === input ? Object.prototype.toString.call(input) : String(input);
}
function isAsyncIterable(input: unknown): input is AsyncIterable<Uint8Array> {
  return (
    !!input &&
    typeof input === 'object' &&
    Symbol.asyncIterator in input &&
    typeof input[Symbol.asyncIterator] === 'function'
  );
}
// A detached, single-use view of the already validated relationship part.
async function* relationshipXml(bytes: Uint8Array) {
  yield bytes;
}

class HyperlinkReader extends StreamEvents<LinkEvents> {
  readonly #links: Link[] = [];
  readonly iterator: AsyncGenerator<Uint8Array>;
  constructor(
    readonly workbook: WorkbookReader,
    readonly id: string,
    readonly options: ReturnType<typeof settings>,
    { bytes, rels }: { bytes: Uint8Array; rels: Relationships },
  ) {
    super();
    this.iterator = relationshipXml(bytes);
    for (const [rId, rel] of rels)
      if (rel.kind === 'hyperlink')
        this.#links.push({
          type: RelationshipType.Hyperlink,
          rId,
          target: rel.target,
          targetMode: 'External',
        });
  }
  get count() {
    return this.#links.length;
  }
  each(visit: (link: Link) => void) {
    this.#links.forEach(visit);
  }
  async read() {
    try {
      for await (const _ of this.iterator) this.each((link) => this.emit('hyperlink', link));
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }
}

type Entry =
  | { type: 'styles' | 'shared-strings' | 'workbook' }
  | { type: 'worksheet' | 'hyperlinks'; id: string };
type Events = {
  entry: Entry;
  worksheet: ArchiveSheet;
  hyperlinks: HyperlinkReader;
  'shared-strings': StringEvent;
  error: unknown;
  end: void;
  finished: void;
};
// Keep the raw ExcelJS record for enumeration, spreading and JSON, while
// supporting the documented {eventType, value} loop for every entry kind.
function stringRecord(value: StringEvent) {
  return Object.defineProperties(
    { ...value, eventType: 'shared-strings' as const, value },
    { eventType: { enumerable: false }, value: { enumerable: false } },
  );
}

type Parsed =
  | ReturnType<typeof stringRecord>
  | { eventType: 'worksheet'; value: ArchiveSheet }
  | { eventType: 'hyperlinks'; value: HyperlinkReader };

const modes = {
  worksheets: ['emit', 'ignore'],
  sharedStrings: ['cache', 'emit', 'ignore'],
  hyperlinks: ['cache', 'emit', 'ignore'],
  styles: ['cache', 'ignore'],
  entries: ['emit', 'ignore'],
} as const;
// These public choices also decide which options have an effect.
for (const values of Object.values(modes)) Object.freeze(values);
Object.freeze(modes);

const defaults = {
  worksheets: 'emit',
  sharedStrings: 'cache',
  hyperlinks: 'ignore',
  styles: 'ignore',
  entries: 'ignore',
} as const satisfies WorkbookStreamReaderOptions;
// An undefined option takes its default. As in ExcelJS, any other value that
// is not a choice has no effect, which is the meaning of 'ignore'.
function settings(options: WorkbookStreamReaderOptions) {
  const result = { ...defaults, ...options } satisfies WorkbookStreamReaderOptions;
  for (const key of Object.keys(modes) as (keyof typeof modes)[]) {
    if (result[key] === undefined) Object.assign(result, { [key]: defaults[key] });
    else if (!(modes[key] as readonly string[]).includes(result[key]))
      Object.assign(result, { [key]: 'ignore' });
  }
  return Object.freeze(result);
}

export interface WorkbookReader extends StreamEvents<Events> {}
export class WorkbookReader extends StreamingWorkbook {
  #model: WorkbookPart | WorkbookModel | undefined;
  /** Assigned documents give way to metadata after the workbook entry in ZIP order. */
  override get model(): WorkbookPart | WorkbookModel | undefined {
    return structuredClone(this.#model);
  }
  override set model(value: WorkbookPart | WorkbookModelInput | undefined) {
    if (value && 'worksheets' in value) {
      // A document assignment cannot replace the validated archive or its sheet handles.
      const draft = new Workbook();
      draft.model = value;
      this.#model = draft.model;
    } else {
      this.#model = structuredClone(value);
    }
  }
  static readonly Options = modes;
  readonly options: ReturnType<typeof settings>;
  readonly #defaults: ReturnType<typeof settings>;
  sharedStrings: SharedString[] | undefined;
  #active = false;
  readonly #emptyStyles = streamStyles().view;
  #styles = this.#emptyStyles;
  get styles() {
    return this.#styles;
  }
  #stream: AsyncIterable<Uint8Array> | undefined;
  #workbookRels: Awaited<ReturnType<typeof readPackage>>['workbookRels'] | undefined;
  get stream() {
    return this.#stream;
  }
  get workbookRels() {
    return this.#workbookRels;
  }
  constructor(
    readonly input: StreamInput,
    options: WorkbookStreamReaderOptions = {},
  ) {
    super();
    Object.assign(this, streamLabels);
    initializeEvents(this);
    this.options = this.#defaults = settings(options);
  }
  async *parse(
    input = this.input,
    options: WorkbookStreamReaderOptions = this.options,
  ): AsyncGenerator<Parsed> {
    if (this.#active) throw new Error('Workbook reader already active');
    // As in ExcelJS, null keeps the input and options of the constructor.
    input ||= this.input;
    options ??= this.options;
    const iterable = isAsyncIterable(input);
    if (typeof input !== 'string' && !iterable && !isBlob(input) && !isWebSource(input))
      throw new Error('Could not recognise input: ' + describe(input));
    const config = options === this.#defaults ? this.#defaults : settings(options);
    const budget = new Budget(config, streamingDefaults);
    this.#active = true;
    // Reuse clears stale archive metadata. A caller-supplied document is
    // still visible to the entry listener until a new workbook part arrives.
    if (this.#model && !('worksheets' in this.#model)) this.#model = undefined;
    this.sharedStrings = undefined;
    this.#workbookRels = undefined;
    this.#styles = this.#emptyStyles;
    this.#stream = isAsyncIterable(input) ? input : undefined;
    try {
      const archive = await StagedArchive.open(input, budget, (stream) => {
        this.#stream = stream;
      });
      const loop = archive.loop();
      try {
        const model = await readPackage(archive, budget, config.styles === 'cache');
        this.properties = { date1904: model.metadata.properties.date1904 ?? false };
        this.defaultFont = model.defaultFont;
        const entry = (info: Entry) => {
          if (config.entries !== 'emit') return;
          for (const item of budget.lend(info)) this.emit('entry', item);
        };
        const deferred: Tab[] = [];
        const owner = this;
        function* worksheet(tab: Tab): Generator<Parsed> {
          entry({ type: 'worksheet', id: tab.number });
          if (config.worksheets === 'ignore') return;
          const chunks = archive.sheet(archive.entries.get(tab.path)!);
          const value = new WorksheetReader<AsyncIterable<Uint8Array>, WorkbookReader>(
            { workbook: owner, id: tab.id, entry: chunks, options: config },
            {
              budget,
              styles: model.styles,
              dynamicCells: model.dynamicCells,
              strings: owner.sharedStrings ?? [],
              properties: owner.properties,
              name: tab.name,
              state: tab.state,
            },
          );
          yield* budget.lend<Parsed>({ eventType: 'worksheet', value });
        }
        for (const path of archive.entries.keys()) {
          budget.checkpoint();
          const tab = model.tabs.get(path),
            links = model.relationships.get(path);
          // Preflight validates the catalog before any callbacks, but the public
          // relationship list becomes visible in ZIP order.
          if (path === model.workbookRelsPath) this.#workbookRels = model.workbookRels;
          else if (path === model.workbook) {
            entry({ type: 'workbook' });
            this.#model = model.metadata;
          } else if (path === model.stylesPath) {
            entry({ type: 'styles' });
            this.#styles = model.styleView ?? this.#emptyStyles;
          } else if (path === model.stringsPath) {
            entry({ type: 'shared-strings' });
            if (config.sharedStrings === 'ignore') continue;
            if (config.sharedStrings === 'cache') this.sharedStrings = [];
            for await (const item of model.strings()) {
              if (this.sharedStrings) this.sharedStrings.push(item.text);
              else yield* budget.lend(stringRecord(item));
            }
          } else if (links) {
            entry({ type: 'hyperlinks', id: links.number });
            const part = await model.links(links);
            if (config.hyperlinks === 'emit')
              yield* budget.lend<Parsed>({
                eventType: 'hyperlinks',
                value: new HyperlinkReader(this, links.number, config, part),
              });
          } else if (tab) {
            if (this.sharedStrings && this.#workbookRels) yield* worksheet(tab);
            else deferred.push(tab);
          }
        }
        for (const tab of deferred) {
          budget.checkpoint();
          yield* worksheet(tab);
        }
        budget.checkpoint();
      } finally {
        const left = loop.release();
        // The clock runs again while a kept sheet is read.
        budget.pause();
        await left;
      }
    } finally {
      this.#active = false;
    }
  }
  /**
   * Yield each sheet. It can be read once, in the loop or after it. Until all these sheets
   * are read, the input stays in a private temporary file. That file goes at the latest when
   * nobody has read from it for `limits.timeoutMs` after the loop, when the signal aborts or
   * when the process exits.
   */
  async *[Symbol.asyncIterator](): AsyncGenerator<ArchiveSheet> {
    for await (const event of this.parse()) if (event.eventType === 'worksheet') yield event.value;
  }
  read(input = this.input, options: WorkbookStreamReaderOptions = this.options): Promise<void> {
    return adapt(this.#read(input, options));
  }
  async #read(
    input = this.input,
    options: WorkbookStreamReaderOptions = this.options,
  ): Promise<void> {
    try {
      for await (const event of this.parse(input, options)) {
        if (event.eventType === 'shared-strings') this.emit('shared-strings', event.value);
        else if (event.eventType === 'worksheet') {
          this.emit('worksheet', event.value);
          await event.value.finish();
        } else this.emit('hyperlinks', event.value);
      }
      this.emit('end');
      this.emit('finished');
    } catch (error) {
      this.emit('error', error);
    }
  }
}

installEvents(WorkbookReader.prototype);
