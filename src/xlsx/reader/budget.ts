import { defaultTableCellLimit } from '../../core/table-import.js';

const defaults = {
  maxInputBytes: 16 * 1024 * 1024,
  maxEntries: 1024,
  maxEntryBytes: 16 * 1024 * 1024,
  maxExpandedBytes: 64 * 1024 * 1024,
  maxTagLength: 65536,
  maxDepth: 64,
  maxAttributes: 64,
  maxElements: 2_000_000,
  maxRelationships: 10_000,
  maxRows: 250_000,
  maxColumns: 100_000,
  maxWorksheets: 128,
  maxCells: 250_000,
  maxSharedStrings: 100_000,
  maxText: 8_000_000,
  maxStyles: 10_000,
  maxDefinedRanges: 10000,
  maxValidationRanges: 10000,
  maxConditionalRules: 10000,
  maxConditionalRanges: 10000,
  maxThemeBytes: 1024 * 1024,
  maxImages: 1024,
  maxImageBytes: 16 * 1024 * 1024,
  maxImageAnchors: 10000,
  maxNotes: 10000,
  maxNoteShapes: 10000,
  maxTables: 1024,
  maxTableCells: defaultTableCellLimit,
  maxMerges: 10_000,
  timeoutMs: 10000,
};
export type XlsxReadLimits = Readonly<typeof defaults>;
export interface XlsxReadOptions {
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
  'LIMIT' | 'ABORTED' | 'ARCHIVE' | 'XML' | 'PACKAGE' | 'UNSUPPORTED' | 'DATA';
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

  constructor({ limits, signal, ignoreNodes = [], maxRows, maxCols }: XlsxReadOptions = {}) {
    if (!Array.isArray(ignoreNodes) || ignoreNodes.some((name) => typeof name !== 'string'))
      throw new RangeError('Expected worksheet section names');
    this.#ignored = new Set(ignoreNodes);
    this.#maxRows = itemLimit(maxRows);
    this.#maxCols = itemLimit(maxCols);
    const settings = { ...defaults, ...limits };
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
   * caller holds an item meanwhile, the limit applies to that one pause. */
  async wait<T>(start: () => Promise<T>): Promise<T> {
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
    active = this;
    try {
      return read();
    } finally {
      active = previous;
    }
  }
  checkpoint(): void {
    if (this.signal?.aborted) invalid('ABORTED');
    if (this.#held === undefined && performance.now() >= this.#end)
      throw new XlsxReadError('LIMIT', 'timeoutMs');
  }
  check(key: keyof XlsxReadLimits, value: number): void {
    if (!Number.isSafeInteger(value) || value < 0 || value > this.limits[key])
      throw new XlsxReadError('LIMIT', key);
  }
  take(key: keyof XlsxReadLimits, amount = 1): void {
    const total = (this.#used.get(key) ?? 0) + amount;
    this.check(key, total);
    this.#used.set(key, total);
  }
}
