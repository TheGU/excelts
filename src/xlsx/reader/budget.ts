import { defaultCellLimit } from '../../core/limits.js';
import { visitedRanges } from '../../core/range-index.js';

// A document of 5 million ordinary cells fits the 2 GB heap that Node often has by
// default. The other limits aim to keep a small hostile file near the time and memory
// of such a document. Most work grows with the parts that they count. Where ranges or
// rows are searched again for each other range, that work counts as elements too.
const defaults = {
  maxInputBytes: 256 * 1024 * 1024,
  // The most that a ZIP directory counts without ZIP64.
  maxEntries: 65_535,
  maxEntryBytes: 1024 * 1024 * 1024,
  maxExpandedBytes: 2048 * 1024 * 1024,
  maxTagLength: 1024 * 1024,
  maxDepth: 64,
  maxAttributes: 64,
  maxElements: 25_000_000,
  maxRelationships: 500_000,
  maxRows: 2_000_000,
  maxColumns: 1_000_000,
  maxWorksheets: 5000,
  maxCells: defaultCellLimit,
  maxSharedStrings: 5_000_000,
  maxText: 500_000_000,
  maxStyles: 200_000,
  maxDefinedRanges: 100_000,
  maxValidationRanges: 500_000,
  maxConditionalRules: 100_000,
  maxConditionalRanges: 500_000,
  maxThemeBytes: 1024 * 1024,
  maxImages: 10_000,
  maxImageBytes: 256 * 1024 * 1024,
  maxImageAnchors: 100_000,
  maxKeptParts: 10_000,
  maxKeptBytes: 256 * 1024 * 1024,
  maxNotes: 100_000,
  maxNoteShapes: 100_000,
  maxTables: 10_000,
  maxTableCells: defaultCellLimit,
  maxMerges: 500_000,
  maxIgnoredErrors: 100_000,
  timeoutMs: 300_000,
};
export type XlsxReadLimits = Readonly<typeof defaults>;
/** The streaming reader keeps no rows. A sheet of full height with 20 columns
 * costs it time only. */
export const streamingDefaults: XlsxReadLimits = {
  ...defaults,
  maxElements: 100_000_000,
  maxCells: 25_000_000,
  maxText: 1_000_000_000,
};
export interface XlsxReadOptions {
  /** Open an encrypted document in load, read or readFile. */
  password?: string;
  /** Decode a Base64-encoded document in load, read or readFile. */
  base64?: boolean;
  limits?: Partial<XlsxReadLimits>;
  signal?: AbortSignal;
  ignoreNodes?: readonly string[];
  /** Fail as soon as a worksheet has more row records than this. */
  maxRows?: number;
  /** Fail as soon as a row has more cell records than this. */
  maxCols?: number;
}

export type XlsxErrorCode =
  | 'LIMIT'
  | 'ABORTED'
  | 'ARCHIVE'
  | 'XML'
  | 'PACKAGE'
  | 'UNSUPPORTED'
  | 'DATA'
  | 'ENCRYPTED'
  | 'PASSWORD';
export class XlsxReadError extends Error {
  constructor(
    readonly code: XlsxErrorCode,
    readonly limit?: keyof XlsxReadLimits,
    message = `XLSX read failed (${code}${limit ? ', ' + limit : ''})`,
  ) {
    super(message);
    this.name = 'XlsxReadError';
  }
}

export function invalid(code: XlsxErrorCode = 'DATA'): never {
  throw new XlsxReadError(code);
}

// The budget of the read that is running now. It is set only around
// synchronous work, so concurrent loads cannot see each other's.
let active: Budget | undefined;
let records = 0;
/** The part of visitedRanges() that is charged, or belongs to other work. */
let charged = 0;
// Looking at this many ranges takes no longer than reading one XML element.
const rangesPerElement = 64;

/** Omit a record that the model cannot represent, as ExcelJS skips content it
 * does not know. Exhausted budgets, cancellation and broken XML still stop the read. */
export function optional<T>(read: () => T): T | undefined {
  // Many unusable records can follow parsing. Look at the clock and signal here too.
  if (++records % 64 === 0) active?.checkpoint();
  try {
    return read();
  } catch (error) {
    if (error instanceof XlsxReadError && !['PACKAGE', 'UNSUPPORTED', 'DATA'].includes(error.code))
      throw error;
    return undefined;
  }
}

/** Like optional(), for a whole part. One that is not well-formed is left out as well. */
export function optionalPart<T>(read: () => T): T | undefined {
  try {
    return optional(read);
  } catch (error) {
    if (error instanceof XlsxReadError && error.code === 'XML') return undefined;
    throw error;
  }
}

function itemLimit(value: number | undefined): number {
  // ExcelJS treats zero like an omitted option.
  if (!value) return Infinity;
  if (typeof value !== 'number' || value < 0) throw new RangeError('Invalid XLSX item limit');
  return value;
}

export class Budget {
  readonly limits: XlsxReadLimits;
  readonly signal: AbortSignal | undefined;
  #end: number;
  #working = 1;
  /** When the caller took control. Undefined while any reader is at work. */
  #held: number | undefined;
  // These counters are charged for nearly every cell. Keep them off the map.
  #elements = 0;
  #text = 0;
  #cells = 0;
  readonly #used = new Map<keyof XlsxReadLimits, number>();

  readonly #ignored: ReadonlySet<string>;

  ignores(name: string): boolean {
    return this.#ignored.has(name);
  }

  readonly #maxRows: number;
  readonly #maxCols: number;

  // ExcelJS counts records, not coordinates, and starts again on each worksheet.
  checkRows(count: number): void {
    if (count > this.#maxRows)
      throw new XlsxReadError('LIMIT', undefined, `Max row count (${this.#maxRows}) exceeded`);
  }
  checkCols(count: number): void {
    if (count > this.#maxCols)
      throw new XlsxReadError('LIMIT', undefined, `Max column count (${this.#maxCols}) exceeded`);
  }

  constructor(options?: XlsxReadOptions | null, base = defaults) {
    // As in ExcelJS, null stands for no options.
    const { limits, signal, ignoreNodes = [], maxRows, maxCols } = options ?? {};
    if (!Array.isArray(ignoreNodes) || ignoreNodes.some((name) => typeof name !== 'string'))
      throw new RangeError('Expected worksheet section names');
    this.#ignored = new Set(ignoreNodes);
    this.#maxRows = itemLimit(maxRows);
    this.#maxCols = itemLimit(maxCols);
    const settings = { ...base, ...limits };
    for (const [key, value] of Object.entries(settings)) {
      if (!Object.hasOwn(defaults, key) || !Number.isSafeInteger(value) || value < 1)
        throw new RangeError('Invalid XLSX read limits');
    }
    this.limits = Object.freeze(settings);
    this.signal = signal;
    this.#end = performance.now() + settings.timeoutMs;
  }
  /** Stop the clock. The time until resume() belongs to the caller. */
  pause(): void {
    if (--this.#working === 0) this.#held = performance.now();
  }
  resume(): void {
    this.#working++;
    if (this.#held === undefined) return;
    this.#end += performance.now() - this.#held;
    this.#held = undefined;
  }
  /** Yield one item to the caller, who may take any time to ask for the next. */
  *lend<T>(item: T): Generator<T, void, undefined> {
    this.pause();
    try {
      yield item;
    } finally {
      this.resume();
    }
  }
  // Bound a pending iterator.next() even when the source never yields a byte.
  next<T>(iterator: AsyncIterator<T>): Promise<IteratorResult<T>> {
    return this.wait(() => iterator.next());
  }
  /** Await work that may never settle, within the time limit and signal. If a
   * caller holds an item meanwhile, the limit applies to that one pause.
   * Work in the background does not keep a Node process alive. */
  async wait<T>(start: () => Promise<T>, background = false): Promise<T> {
    this.checkpoint();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let stop: () => void = () => {};
    const stopped = new Promise<never>((_, reject) => {
      stop = () => reject(new XlsxReadError('ABORTED'));
      const timeout = () => {
        const end = this.#held === undefined ? this.#end : this.#held + this.limits.timeoutMs;
        const left = end - performance.now();
        if (left <= 0) reject(new XlsxReadError('LIMIT', 'timeoutMs'));
        else timer = setTimeout(timeout, Math.min(Math.ceil(left), 2147483647));
        if (background) timer?.unref();
      };
      timeout();
      this.signal?.addEventListener('abort', stop, { once: true });
    });
    try {
      return await Promise.race([start(), stopped]);
    } finally {
      clearTimeout(timer);
      this.signal?.removeEventListener('abort', stop);
    }
  }
  /** Run synchronous reading with these limits applied to every optional record. */
  run<T>(read: () => T): T {
    const previous = active;
    if (previous !== this) charged = visitedRanges();
    active = this;
    try {
      return read();
    } finally {
      active = previous;
    }
  }
  checkpoint(): void {
    if (active === this) {
      const elements = Math.floor((visitedRanges() - charged) / rangesPerElement);
      charged += elements * rangesPerElement;
      if (elements) this.take('maxElements', elements);
    }
    if (this.signal?.aborted) invalid('ABORTED');
    if (this.#held === undefined && performance.now() >= this.#end)
      throw new XlsxReadError('LIMIT', 'timeoutMs');
  }
  check(key: keyof XlsxReadLimits, value: number): void {
    if (!Number.isSafeInteger(value) || value < 0 || value > this.limits[key])
      throw new XlsxReadError('LIMIT', key);
  }
  take(key: keyof XlsxReadLimits, amount = 1): void {
    if (key === 'maxElements') {
      this.check(key, this.#elements + amount);
      this.#elements += amount;
      return;
    }
    if (key === 'maxText') {
      this.check(key, this.#text + amount);
      this.#text += amount;
      return;
    }
    if (key === 'maxCells') {
      this.check(key, this.#cells + amount);
      this.#cells += amount;
      return;
    }
    const total = (this.#used.get(key) ?? 0) + amount;
    this.check(key, total);
    this.#used.set(key, total);
  }
}
