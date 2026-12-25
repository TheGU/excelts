import {
  closeSync,
  ftruncateSync,
  mkdtempSync,
  openSync,
  readSync,
  rmSync,
  writeSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const LIMIT = 64 * 1024;
const empty = Buffer.alloc(0);

function spillFile(base: string) {
  let size = 0;
  let dir: string | undefined;
  let fd: number | undefined;
  function writeAll(chunk: Buffer) {
    if (fd === undefined) {
      dir = mkdtempSync(join(base, 'excelts-'));
      fd = openSync(join(dir, 'spool'), 'wx+', 0o600);
    }
    let offset = 0;
    while (offset < chunk.length) {
      const written = writeSync(fd, chunk, offset, chunk.length - offset, size);
      if (!written) throw new Error('Cannot advance worksheet spool');
      offset += written;
      size += written;
    }
  }
  /** Give the disk space back. Later writes start over in the same file. */
  function clear() {
    if (fd !== undefined) ftruncateSync(fd, 0);
    size = 0;
  }
  function dispose() {
    if (fd !== undefined) closeSync(fd);
    fd = undefined;
    if (dir) rmSync(dir, { recursive: true, force: true });
  }
  function copyTo(destination: Buffer, start: number) {
    if (fd === undefined) return;
    let offset = 0;
    const length = Math.min(destination.length, size - start);
    while (offset < length) {
      const n = readSync(fd, destination, offset, length - offset, start + offset);
      if (!n) throw new Error('Cannot read worksheet snapshot');
      offset += n;
    }
  }
  return {
    get size() {
      return size;
    },
    writeAll,
    clear,
    dispose,
    copyTo,
  };
}

// Double a small block as it fills. Most worksheets never need a full one.
function grow(block: Buffer, used: number, needed: number) {
  if (block.length >= needed) return block;
  const larger = Buffer.allocUnsafeSlow(Math.min(LIMIT, Math.max(1024, needed, 2 * used)));
  block.copy(larger, 0, 0, used);
  return larger;
}

/** Observed input is kept separate from the validated single-use row spool. */
export function createWorksheetBuffer(base: string = tmpdir()) {
  let block: Buffer | undefined;
  let used = 0;
  let cursor = 0;
  let overflow: ReturnType<typeof spillFile> | undefined;
  /** Returns the encoded input. */
  function append(input: string | Uint8Array, corked: boolean): Uint8Array {
    const bytes = typeof input === 'string' ? Buffer.from(input) : input;
    // A full block remains visible until the following byte arrives.
    // Skip discarded blocks in a large uncorked write.
    let pos = 0;
    if (!corked && used + bytes.length > LIMIT) {
      const keep = ((used + bytes.length - 1) % LIMIT) + 1;
      pos = bytes.length - keep;
      used = 0;
      cursor = 0;
    }
    while (pos < bytes.length) {
      if (used === LIMIT && block) {
        overflow ??= spillFile(base);
        overflow.writeAll(block);
        used = 0;
      }
      const n = Math.min(LIMIT - used, bytes.length - pos);
      block = grow(block ?? empty, used, used + n);
      block.set(bytes.subarray(pos, pos + n), used);
      used += n;
      pos += n;
    }
    return bytes;
  }
  // Read only the requested interval, even with many blocks on disk.
  function copy(limit: number) {
    const spilled = overflow?.size ?? 0;
    const length = Math.min(limit, spilled + used - cursor);
    const result = Buffer.alloc(length);
    if (cursor < spilled) overflow?.copyTo(result, cursor);
    const fromDisk = Math.max(0, spilled - cursor);
    if (fromDisk < length) block?.copy(result, fromDisk, Math.max(0, cursor - spilled), used);
    return result;
  }
  function snapshot(): Uint8Array | null {
    return block ? copy(Infinity) : null;
  }
  function read(size?: number): Uint8Array {
    if (size !== undefined && (!Number.isSafeInteger(size) || size < 0))
      throw new RangeError('Invalid byte count');
    const result = copy(size || Infinity);
    if (!size) {
      clear();
      return result;
    }
    cursor += result.length;
    if (overflow && cursor >= overflow.size) {
      cursor -= overflow.size;
      overflow.dispose();
      overflow = undefined;
    }
    // A fully consumed partial block remains writable at its old offset.
    if (!overflow && cursor === LIMIT) clear();
    return result;
  }
  function clear() {
    cursor = 0;
    block = undefined;
    used = 0;
    overflow?.dispose();
    overflow = undefined;
  }
  return {
    bufSize: LIMIT,
    append,
    snapshot,
    read,
    clear,
    /** Bytes still observed. The window can roll over or be drained at any time. */
    get length() {
      return (overflow?.size ?? 0) + used - cursor;
    },
  };
}

/**
 * A byte queue whose writer never waits. It holds up to one block in memory
 * and the rest in a private file, which is reused once the reader catches up.
 */
export function createSpool(base: string = tmpdir()) {
  const file = spillFile(base);
  // Bytes leave in order: the unread end of the file first, then the block.
  let fileStart = 0;
  let block: Buffer = empty;
  let used = 0;
  let size = 0;
  let taken = 0;
  let limit = 0;
  let state: 'open' | 'ended' | 'disposed' = 'open';
  let reading = false;
  let wake: ((chunk?: Uint8Array) => void) | undefined;

  function take(): Uint8Array | undefined {
    const ready = Math.min(limit, size) - taken;
    if (ready <= 0) return undefined;
    let chunk: Buffer;
    if (file.size) {
      chunk = Buffer.allocUnsafeSlow(Math.min(LIMIT, ready, file.size - fileStart));
      file.copyTo(chunk, fileStart);
      fileStart += chunk.length;
      if (fileStart === file.size) {
        file.clear();
        fileStart = 0;
      }
    } else {
      // The reader keeps this memory. Move a rest that has to stay.
      chunk = block.subarray(0, Math.min(ready, used));
      const rest = block.subarray(chunk.length, used);
      used = rest.length;
      block = used ? Buffer.concat([rest], LIMIT) : empty;
    }
    taken += chunk.length;
    return chunk;
  }
  function notify(chunk?: Uint8Array) {
    const resume = wake;
    wake = undefined;
    resume?.(chunk);
  }
  /** Add bytes and let the reader take the queue up to the given position. */
  function append(input: string | Uint8Array, released = limit) {
    if (state !== 'open') throw new Error('Spool is no longer writable');
    const bytes = typeof input === 'string' ? Buffer.from(input) : input;
    limit = Math.max(limit, released);
    let pos = 0;
    while (pos < bytes.length) {
      if (used === LIMIT) {
        // Skip the disk for a reader that is already waiting.
        const next = wake && take();
        if (next) notify(next);
        if (used === LIMIT) {
          file.writeAll(block);
          used = 0;
        } else if (!used) block = Buffer.allocUnsafeSlow(LIMIT);
      }
      const n = Math.min(LIMIT - used, bytes.length - pos);
      block = grow(block, used, used + n);
      block.set(bytes.subarray(pos, pos + n), used);
      used += n;
      pos += n;
      size += n;
    }
    release(limit);
  }
  function release(position: number) {
    limit = Math.max(limit, position);
    if (Math.min(limit, size) > taken) notify();
  }
  /** Release everything and let the reader finish. */
  function end() {
    if (state !== 'open') return;
    state = 'ended';
    limit = Infinity;
    notify();
  }
  async function* read(): AsyncGenerator<Uint8Array, void> {
    if (reading) throw new Error('Spool can only be read once');
    reading = true;
    try {
      while (true) {
        const chunk = take();
        if (chunk) yield chunk;
        else if (state !== 'open') return;
        else {
          const handed = await new Promise<Uint8Array | undefined>((resolve) => {
            wake = resolve;
          });
          if (handed) yield handed;
        }
      }
    } finally {
      dispose();
    }
  }
  function dispose() {
    if (state === 'disposed') return;
    state = 'disposed';
    limit = 0;
    file.dispose();
    block = empty;
    notify();
  }
  return {
    get size() {
      return size;
    },
    /** Whether the reader has any bytes, which nothing can take back. */
    get started() {
      return taken > 0;
    },
    append,
    release,
    end,
    read,
    dispose,
  };
}
