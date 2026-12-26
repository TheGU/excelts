import { PassThrough, Readable, Stream } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { createDeflateRaw, crc32, type ZlibOptions } from 'node:zlib';
import { createHash } from 'node:crypto';
import { writeFile } from 'node:fs/promises';
import { close, createReadStream, open, read } from 'node:fs';
import { setImmediate } from 'node:timers/promises';

// Buffer accepts both Base64 alphabets and ignores whitespace. It also
// silently skips invalid characters, so check the complete payload first.
function base64Length(text: string): number {
  let digits = 0;
  let padding = 0;
  for (let i = 0; i < text.length; i++) {
    const c = text.charCodeAt(i);
    if (c === 9 || c === 10 || c === 13 || c === 32) continue;
    if (c === 61) {
      if (++padding > 2) throw new TypeError('Invalid Base64 padding');
      continue;
    }
    if (
      padding ||
      !(
        (c >= 65 && c <= 90) ||
        (c >= 97 && c <= 122) ||
        (c >= 48 && c <= 57) ||
        c === 43 ||
        c === 47 ||
        c === 45 ||
        c === 95
      )
    )
      throw new TypeError('Invalid Base64 text');
    digits++;
  }
  if (digits % 4 === 1 || (padding && (digits + padding) % 4 !== 0))
    throw new TypeError('Invalid Base64 length');
  return Math.floor((digits * 3) / 4);
}

export function encodeStreamText(
  text: string,
  encoding: string,
  checkSize: (size: number) => void,
): Uint8Array {
  if (typeof encoding !== 'string' || !Buffer.isEncoding(encoding))
    throw Object.assign(new TypeError('Unknown stream encoding'), { code: 'ERR_UNKNOWN_ENCODING' });
  let length: number;
  switch (encoding.toLowerCase()) {
    case 'hex':
      if (text.length % 2 || /[^0-9a-fA-F]/.test(text))
        throw new TypeError('Invalid hexadecimal text');
      length = text.length / 2;
      break;
    case 'base64':
    case 'base64url':
      length = base64Length(text);
      break;
    case 'latin1':
    case 'binary':
    case 'ascii':
      if (/[^\x00-\xff]/.test(text)) throw new TypeError('Expected one byte per character');
      length = text.length;
      break;
    default:
      length = Buffer.byteLength(text, encoding);
  }
  checkSize(length);
  const bytes = Buffer.alloc(length);
  if (bytes.write(text, encoding) !== length) throw new TypeError('Incomplete stream encoding');
  return bytes;
}

/** One of many hashes in a row. Web Crypto takes 25 times as long for them. */
export function hashRound(
  algorithm: string,
  bytes: Uint8Array,
  round: number,
): Uint8Array | Promise<Uint8Array> {
  const hash = createHash(algorithm.replace('-', '')).update(bytes).digest();
  // Timers, aborts and other work get a turn in between.
  return round % 1000 ? hash : setImmediate(hash);
}

export function validateFileEncoding(encoding?: string) {
  if (!encoding || Buffer.isEncoding(encoding)) return;
  // Node fs accepts the special label "buffer" for reads only.
  const code = encoding === 'buffer' ? 'ERR_UNKNOWN_ENCODING' : 'ERR_INVALID_ARG_VALUE';
  throw Object.assign(new TypeError('Invalid file encoding: ' + encoding), { code });
}

export function saveFile(path: string, bytes: Uint8Array): Promise<void> {
  return writeFile(path, bytes);
}

export function fileSource(path: string): AsyncIterable<Uint8Array> {
  return createReadStream(path);
}

/** A workbook or CSV file. ExcelJS names the path of a missing one. */
export function documentSource(path: string): AsyncIterable<Uint8Array> {
  type Opened = (error: Error | null, fd?: number) => void;
  function openDocument(target: string, flags: string, mode: number, done: Opened) {
    open(target, flags, mode, (error, fd) => {
      if (error?.code !== 'ENOENT') return done(error, fd);
      // Keep the code, errno, syscall and path of the system error.
      done(Object.assign(new Error('File not found: ' + path, { cause: error }), error));
    });
  }
  return createReadStream(path, { fs: { open: openDocument, read, close } });
}

export { createOutput } from './output-node.js';
export { createSpool, createWorksheetBuffer } from './spool-node.js';

export { stageInput } from './input-node.js';
export { nextTick as scheduleStreamEvent } from 'node:process';
export { setImmediate as nextTurn } from 'node:timers';
export { EventEmitter as ReaderEvents } from 'node:events';

export function outputBytes(data: Uint8Array): Uint8Array {
  // Keep the backing store exact even for tiny CSV files and sliced encoders.
  if (data.byteOffset !== 0 || data.byteLength !== data.buffer.byteLength)
    data = Uint8Array.from(data);
  return Buffer.from(data.buffer, data.byteOffset, data.byteLength);
}

// Pre-iterator Node streams expose a readable flag and pipe(). Start piping
// only when the format opens the iterator. Object mode keeps CSV text and
// byte chunks distinct and leaves validation to the existing format parser.
export function legacyInput<T>(source: unknown): AsyncIterable<T> | undefined {
  if (
    !(source instanceof Stream) ||
    !('readable' in source) ||
    source.readable !== true ||
    typeof source.pipe !== 'function'
  )
    return undefined;
  return {
    [Symbol.asyncIterator]() {
      const bridge = new PassThrough({ objectMode: true });
      const iterator = bridge[Symbol.asyncIterator]();
      const fail = (error: Error) => bridge.destroy(error);
      let closed = false;
      const close = () => {
        closed = true;
      };
      source.on('error', fail);
      source.once('close', close);
      bridge.once('close', () => {
        if (
          !closed &&
          !bridge.writableEnded &&
          'destroy' in source &&
          typeof source.destroy === 'function'
        ) {
          try {
            source.destroy();
          } catch {
            /* Preserve the original read failure. */
          }
        }
        source.removeListener('error', fail);
        source.removeListener('close', close);
      });
      let started = false;
      return {
        next() {
          // Attach the consumer and its cancellation handling before a pipe
          // can synchronously publish data, abort or throw.
          const pending = iterator.next();
          if (!started) {
            started = true;
            try {
              source.pipe(bridge);
            } catch (error) {
              bridge.destroy(
                error instanceof Error
                  ? error
                  : new Error('Could not pipe input', { cause: error }),
              );
            }
          }
          return pending;
        },
        async return() {
          // Release a pending next() as well as a paused source.
          bridge.destroy();
          return { done: true, value: undefined };
        },
      };
    },
  };
}

// An async iterator's return() alone can wait forever behind a pending read.
export function stopInput(source: AsyncIterable<unknown>): void {
  if (source instanceof Readable) source.destroy();
}

// The native transform can read ahead only up to its stream watermarks.
// Compute the checksum on the original chunks before handing them to zlib.
export async function deflateRaw(
  input: AsyncIterable<Uint8Array>,
  options: ZlibOptions,
  signal: AbortSignal,
  write: (chunk: Uint8Array<ArrayBuffer>) => Promise<void>,
) {
  let size = 0;
  let crc = 0;
  try {
    await pipeline(
      async function* () {
        for await (const chunk of input) {
          signal.throwIfAborted();
          size += chunk.length;
          crc = crc32(chunk, crc);
          yield chunk;
        }
      },
      createDeflateRaw(options),
      async (output) => {
        for await (const chunk of output) await write(chunk);
      },
      { signal },
    );
  } catch (error) {
    // Node's pipeline substitutes an AbortError for the caller's reason.
    signal.throwIfAborted();
    throw error;
  }
  return { size, crc };
}
