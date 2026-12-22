import { closeSync, mkdtempSync, openSync, readSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const LIMIT = 64 * 1024;

function spillFile(base: string) {
  let size = 0;
  let dir: string | undefined;
  let path: string | undefined;
  let fd: number | undefined;
  function writeAll(chunk: Buffer) {
    if (fd === undefined) {
      dir = mkdtempSync(join(base, 'excelts-'));
      path = join(dir, 'spool');
      fd = openSync(path, 'wx+', 0o600);
    }
    let offset = 0;
    while (offset < chunk.length) {
      const written = writeSync(fd, chunk, offset, chunk.length - offset);
      if (!written) throw new Error('Cannot advance worksheet spool');
      offset += written;
      size += written;
    }
  }
  function close() {
    if (fd !== undefined) {
      closeSync(fd);
      fd = undefined;
    }
    return path;
  }
  function dispose() {
    close();
    if (dir) rmSync(dir, { recursive: true, force: true });
  }
  // Positional reads leave the next append at the end of the file.
  function copyTo(destination: Buffer) {
    if (fd === undefined) return;
    let offset = 0;
    while (offset < size) {
      const n = readSync(fd, destination, offset, size - offset, offset);
      if (!n) throw new Error('Cannot read worksheet snapshot');
      offset += n;
    }
  }
  return {
    get size() {
      return size;
    },
    writeAll,
    close,
    dispose,
    copyTo,
  };
}

/** Observed input is kept separate from the validated single-use row spool. */
export function createWorksheetBuffer(base: string = tmpdir()) {
  let block: Buffer | undefined;
  let used = 0;
  let overflow: ReturnType<typeof spillFile> | undefined;
  function append(input: string | Uint8Array, corked: boolean) {
    const bytes = typeof input === 'string' ? Buffer.from(input) : input;
    if (!bytes.length) return;
    // A full block remains visible until the following byte arrives.
    // Skip discarded blocks in a large uncorked write.
    let pos = 0;
    if (!corked && used + bytes.length > LIMIT) {
      const keep = ((used + bytes.length - 1) % LIMIT) + 1;
      pos = bytes.length - keep;
      used = 0;
    }
    while (pos < bytes.length) {
      if (used === LIMIT && block) {
        overflow ??= spillFile(base);
        overflow.writeAll(block);
        used = 0;
      }
      const n = Math.min(LIMIT - used, bytes.length - pos);
      if (!block || block.length < used + n) {
        const larger = Buffer.alloc(Math.min(LIMIT, Math.max(1024, used + n, 2 * used)));
        block?.copy(larger, 0, 0, used);
        block = larger;
      }
      block.set(bytes.subarray(pos, pos + n), used);
      used += n;
      pos += n;
    }
  }
  function snapshot(): Uint8Array | null {
    if (!block) return null;
    const size = overflow?.size ?? 0;
    const copy = Buffer.alloc(size + used);
    overflow?.copyTo(copy);
    block.copy(copy, size, 0, used);
    return copy;
  }
  function clear() {
    block = undefined;
    used = 0;
    overflow?.dispose();
    overflow = undefined;
  }
  return { bufSize: LIMIT, append, snapshot, clear };
}

/** Synchronous append spool that spills buffered UTF-8 data to private disk. */
export function createSpool(base: string = tmpdir()): {
  append(text: string): void;
  read(): AsyncIterable<Uint8Array>;
  dispose(): void;
} {
  let buffer: string[] = [];
  let bufferedBytes = 0;
  let state: 'writing' | 'reading' | 'disposed' = 'writing';
  const file = spillFile(base);
  function flush() {
    if (bufferedBytes) file.writeAll(Buffer.from(buffer.join(''), 'utf8'));
    buffer = [];
    bufferedBytes = 0;
  }
  const append = (text: string) => {
    if (state !== 'writing') throw new Error('Spool is no longer writable');
    if (!text) return;
    const bytes = Buffer.byteLength(text, 'utf8');
    if (bufferedBytes + bytes > LIMIT) flush();
    if (bytes > LIMIT) file.writeAll(Buffer.from(text, 'utf8'));
    else {
      buffer.push(text);
      bufferedBytes += bytes;
    }
  };
  const read = (): AsyncIterable<Uint8Array> => {
    if (state !== 'writing') throw new Error('Spool can only be read once');
    if (file.size) flush();
    state = 'reading';
    const path = file.close();
    const memory = Buffer.from(buffer.join(''), 'utf8');
    buffer = [];
    return (async function* () {
      try {
        if (!path) {
          if (memory.length) yield memory;
          return;
        }
        const handle = openSync(path, 'r');
        try {
          const chunk = Buffer.alloc(32 * 1024);
          let n: number;
          while ((n = readSync(handle, chunk, 0, chunk.length, null)) > 0)
            yield Uint8Array.from(chunk.subarray(0, n));
        } finally {
          closeSync(handle);
        }
      } finally {
        dispose();
      }
    })();
  };
  const dispose = () => {
    if (state === 'disposed') return;
    state = 'disposed';
    file.dispose();
    buffer = [];
  };
  return { append, read, dispose };
}
