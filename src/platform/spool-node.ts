import { closeSync, mkdtempSync, openSync, readSync, rmSync, writeSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const LIMIT = 64 * 1024;

/** Synchronous append spool that spills buffered UTF-8 data to private disk. */
export function createSpool(base: string = tmpdir()): {
  append(text: string): void;
  read(): AsyncIterable<Uint8Array>;
  dispose(): void;
} {
  let buffer: string[] = [];
  let bufferedBytes = 0;
  let dir: string | undefined;
  let path: string | undefined;
  let fd: number | undefined;
  let state: 'writing' | 'reading' | 'disposed' = 'writing';
  function writeAll(chunk: Buffer) {
    if (fd === undefined) {
      dir = mkdtempSync(join(base, 'excelts-'));
      path = join(dir, 'spool');
      fd = openSync(path, 'wx', 0o600);
    }
    let offset = 0;
    while (offset < chunk.length) {
      const written = writeSync(fd, chunk, offset, chunk.length - offset);
      if (!written) throw new Error('Cannot advance worksheet spool');
      offset += written;
    }
  }
  function flush() {
    if (bufferedBytes) writeAll(Buffer.from(buffer.join(''), 'utf8'));
    buffer = [];
    bufferedBytes = 0;
  }
  const append = (text: string) => {
    if (state !== 'writing') throw new Error('Spool is no longer writable');
    if (!text) return;
    const bytes = Buffer.byteLength(text, 'utf8');
    if (bufferedBytes + bytes > LIMIT) flush();
    if (bytes > LIMIT) writeAll(Buffer.from(text, 'utf8'));
    else {
      buffer.push(text);
      bufferedBytes += bytes;
    }
  };
  const read = (): AsyncIterable<Uint8Array> => {
    if (state !== 'writing') throw new Error('Spool can only be read once');
    if (fd !== undefined) flush();
    state = 'reading';
    if (fd !== undefined) {
      closeSync(fd);
      fd = undefined;
    }
    const memory = Buffer.from(buffer.join(''), 'utf8');
    buffer = [];
    const file = path;
    return (async function* () {
      try {
        if (!file) {
          if (memory.length) yield memory;
          return;
        }
        const handle = openSync(file, 'r');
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
    if (fd !== undefined) {
      closeSync(fd);
      fd = undefined;
    }
    if (dir) rmSync(dir, { recursive: true, force: true });
    buffer = [];
  };
  return { append, read, dispose };
}
