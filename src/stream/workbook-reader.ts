import { adapt } from '../promise.js';
import type { Tab } from '../xlsx/reader/catalog.js';
import { stageInput } from '#file';
import { Workbook } from '../workbook.js';
import { RelationshipType } from '../core/enums.js';
import { Budget } from '../xlsx/reader/budget.js';
import { directory, partChunks, randomAccess } from '../xlsx/reader/archive.js';
import type { Relationships } from '../xlsx/reader/package.js';
import type { SharedString } from '../xlsx/reader/values.js';
import { Listeners } from './reader-events.js';
import { readPackage, type StringEvent } from './read-package.js';
import { WorksheetReader, type WorkbookStreamReaderOptions } from './worksheet-reader.js';

type Input = string | AsyncIterable<Uint8Array>;
type Link = { type: RelationshipType; rId: string; target: string; targetMode: 'External' };
type LinkEvents = { hyperlink: Link; finished: void; error: unknown };
class HyperlinkReader {
  readonly #events = new Listeners<LinkEvents>();
  readonly #links: Link[] = [];
  constructor(
    readonly id: string,
    rels: Relationships,
  ) {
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
  on<K extends keyof LinkEvents>(name: K, listener: (value: LinkEvents[K]) => void) {
    this.#events.add(name, listener);
    return this;
  }
  async read() {
    try {
      this.each((link) => this.#events.emit('hyperlink', link));
      this.#events.emit('finished', undefined);
    } catch (error) {
      this.#events.emit('error', error);
    }
  }
}

type Entry =
  | { type: 'styles' | 'shared-strings' | 'workbook' }
  | { type: 'worksheet' | 'hyperlinks'; id: string };
type Events = {
  entry: Entry;
  worksheet: WorksheetReader;
  hyperlinks: HyperlinkReader;
  'shared-strings': StringEvent;
  error: unknown;
  end: void;
  finished: void;
};
type Parsed =
  | StringEvent
  | { eventType: 'worksheet'; value: WorksheetReader }
  | { eventType: 'hyperlinks'; value: HyperlinkReader };

const modes = {
  worksheets: ['emit', 'ignore'],
  sharedStrings: ['cache', 'emit', 'ignore'],
  hyperlinks: ['ignore', 'cache', 'emit'],
  styles: ['ignore', 'cache'],
  entries: ['ignore', 'emit'],
} as const;
function settings(options: WorkbookStreamReaderOptions) {
  const result = {
    worksheets: 'emit',
    sharedStrings: 'cache',
    styles: 'ignore',
    hyperlinks: 'ignore',
    entries: 'ignore',
    ...options,
  } satisfies WorkbookStreamReaderOptions;
  for (const key of Object.keys(modes) as (keyof typeof modes)[]) {
    if (!(modes[key] as readonly string[]).includes(result[key]))
      throw new RangeError('Invalid reader option ' + key);
  }
  return Object.freeze(result);
}

export class WorkbookReader extends Workbook {
  static readonly Options = modes;
  readonly #events = new Listeners<Events>();
  readonly options: ReturnType<typeof settings>;
  sharedStrings: SharedString[] | undefined;
  #active = false;
  constructor(
    readonly input: Input,
    options: WorkbookStreamReaderOptions = {},
  ) {
    super();
    this.options = settings(options);
  }
  on<K extends keyof Events>(name: K, listener: (value: Events[K]) => void) {
    this.#events.add(name, listener);
    return this;
  }
  once<K extends keyof Events>(name: K, listener: (value: Events[K]) => void) {
    this.#events.add(name, listener, true);
    return this;
  }
  off<K extends keyof Events>(name: K, listener: (value: Events[K]) => void) {
    this.#events.off(name, listener);
    return this;
  }
  async *parse(
    input = this.input,
    options: WorkbookStreamReaderOptions = this.options,
  ): AsyncGenerator<Parsed> {
    if (this.#active) throw new Error('Workbook reader already active');
    const config = settings(options);
    const budget = new Budget(config);
    this.#active = true;
    this.sharedStrings = undefined;
    try {
      const source = await stageInput(input, budget);
      try {
        const archive = await directory(randomAccess(source), budget);
        try {
          const model = await readPackage(archive, budget, config.styles === 'cache');
          this.properties.date1904 = model.date1904;
          const entry = (info: Entry) => {
            if (config.entries === 'emit') this.#events.emit('entry', info);
          };
          const deferred: Tab[] = [];
          const owner = this;
          async function* worksheet(tab: Tab): AsyncGenerator<Parsed> {
            entry({ type: 'worksheet', id: tab.number });
            if (config.worksheets === 'ignore') return;
            const chunks = partChunks(archive.entries.get(tab.path)!, budget);
            const value = new WorksheetReader(
              { workbook: owner, id: tab.id, entry: chunks, options: config },
              {
                budget,
                styles: model.styles,
                strings: owner.sharedStrings ?? [],
                name: tab.name,
                state: tab.state,
              },
            );
            try {
              yield { eventType: 'worksheet', value };
            } finally {
              value.expire();
              await chunks.return(undefined);
            }
          }
          for (const path of archive.entries.keys()) {
            budget.checkpoint();
            const tab = model.tabs.get(path),
              links = model.relationships.get(path);
            if (path === model.workbook) entry({ type: 'workbook' });
            else if (path === model.stylesPath) entry({ type: 'styles' });
            else if (path === model.stringsPath) {
              entry({ type: 'shared-strings' });
              if (config.sharedStrings === 'ignore') continue;
              if (config.sharedStrings === 'cache') this.sharedStrings = [];
              for await (const item of model.strings()) {
                if (this.sharedStrings) this.sharedStrings.push(item.text);
                else yield item;
              }
            } else if (links) {
              entry({ type: 'hyperlinks', id: links.number });
              const rels = await model.links(links);
              if (config.hyperlinks === 'emit')
                yield { eventType: 'hyperlinks', value: new HyperlinkReader(links.number, rels) };
            } else if (tab) {
              if (this.sharedStrings) yield* worksheet(tab);
              else deferred.push(tab);
            }
          }
          for (const tab of deferred) {
            budget.checkpoint();
            yield* worksheet(tab);
          }
          budget.checkpoint();
        } finally {
          await archive.close();
        }
      } finally {
        await source.dispose();
      }
    } finally {
      this.#active = false;
    }
  }
  async *[Symbol.asyncIterator](): AsyncGenerator<WorksheetReader> {
    for await (const event of this.parse())
      if ('eventType' in event && event.eventType === 'worksheet') yield event.value;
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
        if (!('eventType' in event)) continue;
        if (event.eventType === 'worksheet') {
          this.#events.emit('worksheet', event.value);
          await event.value.read();
        } else this.#events.emit('hyperlinks', event.value);
      }
      this.#events.emit('end', undefined);
      this.#events.emit('finished', undefined);
    } catch (error) {
      this.#events.emit('error', error);
    }
  }
}
