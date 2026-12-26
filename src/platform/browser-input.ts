import { byteChunk } from '../core/bytes.js';
import type { Budget } from '../xlsx/reader/budget.js';
import { blobInput } from './blob-input.js';
import { isWebSource, webChunks, type WebSource } from './web-source.js';

// Bytes wait in the JavaScript heap up to this size before they become a Blob.
const blockSize = 1024 * 1024;

/**
 * Gather a stream into a Blob for random access. Browsers keep large blobs
 * outside the JavaScript heap, and Chromium moves them to disk.
 */
export async function stageInput(
  input: string | AsyncIterable<Uint8Array> | WebSource,
  budget: Pick<Budget, 'checkpoint' | 'next' | 'check' | 'wait'>,
  _base?: string,
  onSource?: (source: AsyncIterable<Uint8Array>) => void,
) {
  budget.checkpoint();
  if (typeof input === 'string')
    throw new Error('File input requires Node.js. Pass a Blob or a stream.');
  // A reader of our own can cancel a stream while a read is pending.
  const source = isWebSource(input) ? webChunks(input) : input;
  const iterator = source[Symbol.asyncIterator]();
  const parts: Blob[] = [];
  const block = new Uint8Array(blockSize);
  let used = 0;
  let size = 0;
  try {
    onSource?.(Symbol.asyncIterator in input ? input : source);
    while (true) {
      budget.checkpoint();
      const step = await budget.next(iterator);
      if (step.done) break;
      const chunk = byteChunk(step.value);
      if (!chunk) throw new TypeError('Input chunks must be Uint8Array');
      size += chunk.byteLength;
      budget.check('maxInputBytes', size);
      for (let offset = 0; offset < chunk.byteLength;) {
        const n = Math.min(blockSize - used, chunk.byteLength - offset);
        block.set(chunk.subarray(offset, offset + n), used);
        used += n;
        offset += n;
        // The Blob takes a copy, so the block can be filled again.
        if (used === blockSize) {
          parts.push(new Blob([block]));
          used = 0;
        }
      }
    }
  } catch (error) {
    // Keep this error if a custom iterator closes without a promise or fails to close.
    void (async () => iterator.return?.())().catch(() => {});
    throw error;
  }
  if (used) parts.push(new Blob([block.subarray(0, used)]));
  return blobInput(new Blob(parts), budget);
}
