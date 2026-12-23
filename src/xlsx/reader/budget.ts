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
}

export type XlsxErrorCode =
  'LIMIT' | 'ABORTED' | 'ARCHIVE' | 'XML' | 'PACKAGE' | 'UNSUPPORTED' | 'DATA';
export class XlsxReadError extends Error {
  constructor(
    readonly code: XlsxErrorCode,
    readonly limit?: keyof XlsxReadLimits,
  ) {
    super(`XLSX read failed (${code}${limit ? ', ' + limit : ''})`);
    this.name = 'XlsxReadError';
  }
}

export function invalid(code: XlsxErrorCode = 'DATA'): never {
  throw new XlsxReadError(code);
}

export class Budget {
  readonly limits: XlsxReadLimits;
  readonly signal: AbortSignal | undefined;
  readonly #end: number;
  readonly #used = new Map<keyof XlsxReadLimits, number>();

  readonly #ignored: ReadonlySet<string>;

  ignores(name: string): boolean {
    return this.#ignored.has(name);
  }

  constructor({ limits, signal, ignoreNodes = [] }: XlsxReadOptions = {}) {
    if (!Array.isArray(ignoreNodes) || ignoreNodes.some((name) => typeof name !== 'string'))
      throw new RangeError('Expected worksheet section names');
    this.#ignored = new Set(ignoreNodes);
    const settings = { ...defaults, ...limits };
    for (const [key, value] of Object.entries(settings)) {
      if (!Object.hasOwn(defaults, key) || !Number.isSafeInteger(value) || value < 1)
        throw new RangeError('Invalid XLSX read limits');
    }
    this.limits = Object.freeze(settings);
    this.signal = signal;
    this.#end = performance.now() + settings.timeoutMs;
  }
  // Bound a pending iterator.next() even when the source never yields a byte.
  async next<T>(iterator: AsyncIterator<T>): Promise<IteratorResult<T>> {
    this.checkpoint();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let stop: () => void = () => {};
    const stopped = new Promise<never>((_, reject) => {
      stop = () => reject(new XlsxReadError('ABORTED'));
      const timeout = () => {
        const left = this.#end - performance.now();
        if (left <= 0) reject(new XlsxReadError('LIMIT', 'timeoutMs'));
        else timer = setTimeout(timeout, Math.min(Math.ceil(left), 2147483647));
      };
      timeout();
      this.signal?.addEventListener('abort', stop, { once: true });
    });
    try {
      return await Promise.race([iterator.next(), stopped]);
    } finally {
      clearTimeout(timer);
      this.signal?.removeEventListener('abort', stop);
    }
  }
  checkpoint(): void {
    if (this.signal?.aborted) invalid('ABORTED');
    if (performance.now() >= this.#end) throw new XlsxReadError('LIMIT', 'timeoutMs');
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
