import { Readable } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import { createDeflateRaw, crc32, type ZlibOptions } from 'node:zlib';
import { writeFile } from 'node:fs/promises';
import { createReadStream } from 'node:fs';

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

export { createOutput } from './output-node.js';
export { createSpool, createWorksheetBuffer } from './spool-node.js';

export { stageInput } from './input-node.js';
export { nextTick as scheduleStreamEvent } from 'node:process';
export { EventEmitter as ReaderEvents } from 'node:events';

export function outputBytes(data: Uint8Array): Uint8Array {
  // Keep the backing store exact even for tiny CSV files and sliced encoders.
  if (data.byteOffset !== 0 || data.byteLength !== data.buffer.byteLength)
    data = Uint8Array.from(data);
  return Buffer.from(data.buffer, data.byteOffset, data.byteLength);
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
