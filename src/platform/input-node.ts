import { byteChunk } from '../core/bytes.js';
import { createReadStream, rmSync } from 'node:fs';
import { Readable } from 'node:stream';
import { mkdtemp, open, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { Budget } from '../xlsx/reader/budget.js';
import { isWebSource, webChunks, type WebSource } from './web-source.js';

// A process can end while a caller still holds a sheet or a loop.
const folders = new Set<string>();
function removeAll() {
  for (const dir of folders)
    try {
      rmSync(dir, { recursive: true, force: true });
    } catch {
      // Leftovers must not change how the process ends.
    }
}
async function createFolder(base: string) {
  const dir = await mkdtemp(join(base, 'excelts-input-'));
  if (!folders.size) process.on('exit', removeAll);
  folders.add(dir);
  return dir;
}
async function removeFolder(dir: string) {
  await rm(dir, { recursive: true, force: true });
  folders.delete(dir);
  if (!folders.size) process.off('exit', removeAll);
}

export async function stageInput(
  input: string | AsyncIterable<Uint8Array> | WebSource,
  budget: Pick<Budget, 'checkpoint' | 'next' | 'check'>,
  base = tmpdir(),
  onSource?: (source: AsyncIterable<Uint8Array>) => void,
): Promise<{
  size: number;
  readUint8Array(offset: number, length: number): Promise<Uint8Array>;
  /** Close the file. From then on it is open only while bytes are read. */
  release(): Promise<void>;
  dispose(): Promise<void>;
}> {
  budget.checkpoint();
  const dir = await createFolder(base);
  const path = join(dir, 'input.zip');
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  let disposed = false;
  const release = async () => {
    const file = handle;
    handle = undefined;
    await file?.close();
  };
  const dispose = async () => {
    if (disposed) return;
    disposed = true;
    try {
      await release();
    } finally {
      await removeFolder(dir);
    }
  };
  try {
    const file = (handle = await open(path, 'wx+', 0o600));
    let size = 0;
    const source: AsyncIterable<Uint8Array> =
      typeof input === 'string'
        ? createReadStream(input)
        : // A reader of our own can cancel a stream while a read is pending.
          isWebSource(input)
          ? webChunks(input)
          : input;
    const iterator = source[Symbol.asyncIterator]();
    try {
      onSource?.(typeof input !== 'string' && Symbol.asyncIterator in input ? input : source);
      while (true) {
        budget.checkpoint();
        const step = await budget.next(iterator);
        if (step.done) break;
        budget.checkpoint();
        const chunk = byteChunk(step.value);
        if (!chunk) throw new TypeError('Input chunks must be Uint8Array');
        size += chunk.byteLength;
        budget.check('maxInputBytes', size);
        let offset = 0;
        while (offset < chunk.byteLength) {
          budget.checkpoint();
          const { bytesWritten } = await file.write(chunk, offset, chunk.byteLength - offset);
          if (!bytesWritten) throw new Error('Cannot advance staged input');
          offset += bytesWritten;
        }
      }
    } catch (e) {
      if (source instanceof Readable) source.destroy();
      // Keep this error if a custom iterator closes without a promise or fails to close.
      void (async () => iterator.return?.())().catch(() => {});
      throw e;
    }
    budget.checkpoint();

    return {
      size,
      async readUint8Array(offset, length) {
        budget.checkpoint();
        if (
          !Number.isSafeInteger(offset) ||
          !Number.isSafeInteger(length) ||
          offset < 0 ||
          length < 0 ||
          offset > size ||
          disposed
        )
          throw new RangeError('Invalid staged input range');
        length = Math.min(length, size - offset);
        const out = new Uint8Array(length);
        let done = 0;
        while (done < length) {
          budget.checkpoint();
          const file = handle ?? (await open(path, 'r'));
          try {
            const { bytesRead } = await file.read(out, done, length - done, offset + done);
            if (!bytesRead) throw new Error('Truncated input spool');
            done += bytesRead;
          } finally {
            if (file !== handle) await file.close();
          }
        }
        return out;
      },
      release,
      dispose,
    };
  } catch (error) {
    await dispose();
    throw error;
  }
}
