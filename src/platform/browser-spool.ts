// The queues of the streaming writer. Waiting blocks are Blobs, which browsers
// keep outside the JavaScript heap.
const LIMIT = 64 * 1024;
const empty = new Uint8Array(0);
const encoder = new TextEncoder();
const encode = (input: string | Uint8Array) =>
  typeof input === 'string' ? encoder.encode(input) : input;

// Double a small block as it fills. Most worksheets never need a full one.
function grow(block: Uint8Array<ArrayBuffer>, used: number, needed: number) {
  if (block.length >= needed) return block;
  const larger = new Uint8Array(Math.min(LIMIT, Math.max(1024, needed, 2 * used)));
  larger.set(block.subarray(0, used));
  return larger;
}

/**
 * The window on the XML of a worksheet. It is read synchronously, so the blocks
 * of a corked sheet stay in memory. Without cork there is one block.
 */
export function createWorksheetBuffer() {
  let full: Uint8Array[] = [];
  let block: Uint8Array<ArrayBuffer> | undefined;
  let used = 0;
  // Bytes consumed from the first block that remains.
  let cursor = 0;
  const spilled = () => full.length * LIMIT;
  function append(input: string | Uint8Array, corked: boolean): Uint8Array {
    const bytes = encode(input);
    // A full block remains visible until the following byte arrives.
    // Skip discarded blocks in a large uncorked write.
    let pos = 0;
    if (!corked && used + bytes.length > LIMIT) {
      pos = bytes.length - (((used + bytes.length - 1) % LIMIT) + 1);
      used = 0;
      cursor = 0;
    }
    while (pos < bytes.length) {
      if (used === LIMIT && block) {
        full.push(block);
        block = undefined;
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
  function copy(limit: number) {
    const result = new Uint8Array(Math.min(limit, spilled() + used - cursor));
    let done = 0;
    let at = cursor;
    while (done < result.length) {
      const index = Math.floor(at / LIMIT);
      const source = full[index] ?? block!.subarray(0, used);
      const part = source.subarray(at % LIMIT, (at % LIMIT) + result.length - done);
      result.set(part, done);
      done += part.length;
      at += part.length;
    }
    return result;
  }
  function clear() {
    cursor = 0;
    full = [];
    block = undefined;
    used = 0;
  }
  function read(size?: number): Uint8Array {
    if (size !== undefined && (!Number.isSafeInteger(size) || size < 0))
      throw new RangeError('Invalid byte count');
    const result = copy(size || Infinity);
    if (!size) clear();
    else {
      cursor += result.length;
      while (full.length && cursor >= LIMIT) {
        full.shift();
        cursor -= LIMIT;
      }
      // A fully consumed partial block remains writable at its old offset.
      if (!full.length && cursor === LIMIT) clear();
    }
    return result;
  }
  return {
    bufSize: LIMIT,
    append,
    snapshot: (): Uint8Array | null => (block ? copy(Infinity) : null),
    read,
    clear,
    /** Bytes still observed. The window can roll over or be drained at any time. */
    get length() {
      return spilled() + used - cursor;
    },
  };
}

/** A byte queue whose writer never waits. It holds up to one block in the heap. */
export function createSpool() {
  // Bytes leave in order: the unread end of the blobs first, then the block.
  let blobs: Blob[] = [];
  let start = 0;
  let block: Uint8Array<ArrayBuffer> = empty;
  let used = 0;
  let size = 0;
  let taken = 0;
  let limit = 0;
  let state: 'open' | 'ended' | 'disposed' = 'open';
  let reading = false;
  let wake: (() => void) | undefined;

  function take(): Uint8Array | Promise<Uint8Array> | undefined {
    const ready = Math.min(limit, size) - taken;
    if (ready <= 0) return undefined;
    const [first] = blobs;
    if (first) {
      const part = first.slice(start, start + ready);
      start += part.size;
      if (start === first.size) {
        blobs.shift();
        start = 0;
      }
      taken += part.size;
      return part.arrayBuffer().then((buffer) => new Uint8Array(buffer));
    }
    // The reader keeps this memory. Move a rest that has to stay.
    const chunk = block.subarray(0, Math.min(ready, used));
    block = block.slice(chunk.length, used);
    used = block.length;
    taken += chunk.length;
    return chunk;
  }
  function notify() {
    const resume = wake;
    wake = undefined;
    resume?.();
  }
  /** Add bytes and let the reader take the queue up to the given position. */
  function append(input: string | Uint8Array, released = limit) {
    if (state !== 'open') throw new Error('Spool is no longer writable');
    const bytes = encode(input);
    limit = Math.max(limit, released);
    for (let pos = 0; pos < bytes.length;) {
      // The Blob takes a copy.
      if (used === LIMIT) {
        blobs.push(new Blob([block]));
        used = 0;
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
        if (chunk) yield await chunk;
        else if (state !== 'open') return;
        else
          await new Promise<void>((resolve) => {
            wake = resolve;
          });
      }
    } finally {
      dispose();
    }
  }
  function dispose() {
    if (state === 'disposed') return;
    state = 'disposed';
    limit = 0;
    blobs = [];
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
