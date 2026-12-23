import { byteChunk } from '../core/bytes.js';
import { createReadStream } from 'node:fs';
import { Readable } from 'node:stream';
import { mkdtemp, open, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import type { Budget } from '../xlsx/reader/budget.js';

export async function stageInput(
  input: string | AsyncIterable<Uint8Array>,
  budget: Pick<Budget, 'checkpoint' | 'next' | 'check'>,
  base = tmpdir(),
  onSource?: (source: AsyncIterable<Uint8Array>) => void,
): Promise<{
  size: number;
  readUint8Array(offset: number, length: number): Promise<Uint8Array>;
  dispose(): Promise<void>;
}> {
  budget.checkpoint();
  const dir = await mkdtemp(join(base, 'excelts-input-'));
  const path = join(dir, 'input.zip');
  let handle: Awaited<ReturnType<typeof open>> | undefined;
  let disposed = false;
  const dispose = async () => {
    if (disposed) return;
    disposed = true;
    try {
      await handle?.close();
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  };
  try {
    const file = (handle = await open(path, 'wx+', 0o600));
    let size = 0;
    const source: AsyncIterable<Uint8Array> =
      typeof input === 'string' ? createReadStream(input) : input;
    const iterator = source[Symbol.asyncIterator]();
    try {
      onSource?.(source);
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
          const { bytesWritten } = await handle.write(chunk, offset, chunk.byteLength - offset);
          if (!bytesWritten) throw new Error('Cannot advance staged input');
          offset += bytesWritten;
        }
      }
    } catch (e) {
      if (source instanceof Readable) source.destroy();
      void iterator.return?.().catch(() => {});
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
          const { bytesRead } = await file.read(out, done, length - done, offset + done);
          if (!bytesRead) throw new Error('Truncated input spool');
          done += bytesRead;
        }
        return out;
      },
      dispose,
    };
  } catch (error) {
    await dispose();
    throw error;
  }
}
