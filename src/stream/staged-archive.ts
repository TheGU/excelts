import { stageInput } from '#file';
import { directory, partChunks, randomAccess } from '../xlsx/reader/archive.js';
import { type Budget, XlsxReadError } from '../xlsx/reader/budget.js';
import { isCompound } from '../xlsx/crypto/signature.js';
import { blobInput, isBlob, type BlobLike } from '../platform/blob-input.js';
import { webChunks, type WebSource } from '../platform/web-source.js';

export type StreamInput = string | AsyncIterable<Uint8Array> | BlobLike | WebSource;
type StagedFile = Awaited<ReturnType<typeof stageInput>>;
type Entries = Awaited<ReturnType<typeof directory>>['entries'];
type Entry = Parameters<typeof partChunks>[0];
interface Hold {
  release(): Promise<void>;
}

// A caller can drop a loop or an unread sheet without telling anyone.
const dropped = new FinalizationRegistry<Hold['release']>((release) => {
  release().catch(() => {});
});
/** Run the callback once, on release or when nothing refers to the hold any more. */
function hold(end: () => Promise<void>): Hold {
  let ended = false;
  const release = async () => {
    if (ended) return;
    ended = true;
    await end();
  };
  const result = { release };
  dropped.register(result, release);
  return result;
}

/**
 * The staged input of one read. The loop over the sheets holds the file, and so does each
 * sheet that was handed out and is not read to its end. ExcelJS copies every sheet to a file
 * of its own, so programs read a sheet after they left the loop. From then on the file also
 * goes when the read is cancelled or when nobody reads for as long as the time limit.
 */
export class StagedArchive {
  readonly #file: StagedFile;
  readonly #budget: Budget;
  #sheets = 0;
  #left = false;
  #removed: Promise<void> | undefined;
  #stopWatching = () => {};
  /** Why the remaining sheets can no longer be read. */
  #reason: unknown;

  private constructor(
    file: StagedFile,
    readonly entries: Entries,
    budget: Budget,
  ) {
    this.#file = file;
    this.#budget = budget;
  }
  static async open(
    input: StreamInput,
    budget: Budget,
    onSource: (source: AsyncIterable<Uint8Array>) => void,
  ) {
    // A Blob is read in place. Other inputs are staged first.
    const file = isBlob(input)
      ? blobInput(input, budget)
      : await stageInput(
          typeof input !== 'string' && !(Symbol.asyncIterator in input) ? webChunks(input) : input,
          budget,
          undefined,
          onSource,
        );
    try {
      if (file.size >= 8 && isCompound(await file.readUint8Array(0, 8)))
        throw new XlsxReadError('ENCRYPTED', undefined, 'Use the document reader');
      const { entries } = await directory(randomAccess(file), budget);
      return new StagedArchive(file, entries, budget);
    } catch (error) {
      await file.dispose();
      throw error;
    }
  }

  /** The loop of the caller. */
  loop(): Hold {
    return hold(() => this.#leave());
  }
  /** The bytes of a sheet for a single read, which can start and end at any time. */
  sheet(entry: Entry): AsyncGenerator<Uint8Array> {
    this.#sheets++;
    const unread = hold(async () => {
      this.#sheets--;
      if (this.#left && !this.#sheets) await this.#remove();
    });
    return this.#chunks(entry, unread);
  }
  async *#chunks(entry: Entry, unread: Hold) {
    try {
      if (this.#reason) throw this.#reason;
      yield* partChunks(entry, this.#budget);
    } catch (error) {
      throw this.#reason ?? error;
    } finally {
      await unread.release();
    }
  }
  async #leave() {
    this.#left = true;
    if (!this.#sheets) return this.#remove();
    try {
      this.#budget.checkpoint();
    } catch (error) {
      return this.#remove(error);
    }
    const watching = new Promise<void>((resolve) => {
      this.#stopWatching = resolve;
    });
    this.#budget
      .wait(() => watching, true)
      .catch((error) => this.#remove(error))
      .catch(() => {});
    await this.#file.release();
  }
  #remove(reason?: unknown): Promise<void> {
    if (!this.#removed) {
      this.#reason = reason;
      this.#stopWatching();
      this.#removed = this.#file.dispose();
    }
    return this.#removed;
  }
}
