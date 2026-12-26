// A Blob gives random access without a copy, in every runtime.
import type { Budget } from '../xlsx/reader/budget.js';

// A structural subset, so that no DOM types are needed.
export interface BlobLike {
  readonly size: number;
  slice(start?: number, end?: number): { arrayBuffer(): Promise<ArrayBuffer> };
}

export function isBlob(input: unknown): input is BlobLike {
  return (
    !!input &&
    typeof input === 'object' &&
    'size' in input &&
    typeof input.size === 'number' &&
    'slice' in input &&
    typeof input.slice === 'function' &&
    'arrayBuffer' in input &&
    typeof input.arrayBuffer === 'function'
  );
}

export function blobInput(blob: BlobLike, budget: Pick<Budget, 'checkpoint' | 'check' | 'wait'>) {
  budget.checkpoint();
  const { size } = blob;
  budget.check('maxInputBytes', size);
  let disposed = false;
  return {
    size,
    async readUint8Array(offset: number, length: number): Promise<Uint8Array> {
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
      const end = Math.min(size, offset + length);
      // A file on a network drive can take forever.
      const buffer = await budget.wait(() => blob.slice(offset, end).arrayBuffer());
      const bytes = new Uint8Array(buffer);
      if (bytes.length !== end - offset) throw new Error('Truncated input');
      return bytes;
    },
    async release() {},
    async dispose() {
      disposed = true;
    },
  };
}
