import {
  Zip,
  ZipDeflate,
  ZipPassThrough,
  strToU8,
  type DeflateOptions,
  type ZipInputFile,
} from 'fflate';
import { deflateRaw } from '#file';

export interface ZlibOptions {
  level: number;
  flush: number;
  finishFlush: number;
  chunkSize: number;
  windowBits: number;
  memLevel: number;
  strategy: number;
  dictionary: ArrayBuffer | ArrayBufferView;
}
export interface ArchiverZipOptions {
  comment: string;
  forceLocalTime: boolean;
  forceZip64: boolean;
  store: boolean;
  zlib: Partial<ZlibOptions>;
}

type NumericSettings = Omit<ZlibOptions, 'dictionary'>;
const ranges = {
  level: [-1, 9],
  chunkSize: [64, 0x7fffffff],
  windowBits: [8, 15],
  memLevel: [1, 9],
  strategy: [0, 4],
  flush: [0, 5],
  finishFlush: [4, 4],
} as const satisfies Record<keyof NumericSettings, readonly [number, number]>;

// A ZIP entry must be decodable independently and end in a complete stream.
// Snapshot only known settings before the writer opens any destination.
function compressionOptions(zlib: Partial<ZlibOptions>) {
  if (!zlib || typeof zlib !== 'object') throw new TypeError('Invalid zlib options');
  for (const key of Object.keys(zlib))
    if (key !== 'dictionary' && !Object.hasOwn(ranges, key))
      throw new RangeError('Unsupported zlib option ' + key);

  const settings: Partial<NumericSettings> = {};
  let tuned = false;
  for (const key of Object.keys(ranges) as (keyof NumericSettings)[]) {
    const value = zlib[key];
    if (value === undefined) continue;
    const [min, max] = ranges[key];
    if (!Number.isSafeInteger(value) || value < min || value > max)
      throw new RangeError('Invalid zlib ' + key);
    settings[key] = value;
    if (key !== 'level') tuned = true;
  }
  if (settings.flush === 4) throw new RangeError('Cannot finish DEFLATE on each flush');
  const { dictionary } = zlib;
  if (
    dictionary !== undefined &&
    (!(dictionary instanceof ArrayBuffer || ArrayBuffer.isView(dictionary)) ||
      dictionary.byteLength !== 0)
  )
    throw new RangeError('ZIP entries cannot require a preset dictionary');

  // Archiver uses best speed unless a level is specified. Keep the original
  // fflate path when callers use only the portable level option.
  return { level: settings.level, native: tuned ? { level: 1, ...settings } : undefined };
}

export function zipOptions(options: Partial<ArchiverZipOptions> = {}) {
  const { comment = '', store = false, zlib = {}, forceZip64 = false } = options;
  if (typeof forceZip64 !== 'boolean') throw new TypeError('Invalid forceZip64 flag');
  const { level = 6, native } = compressionOptions(zlib);
  if (typeof comment !== 'string' || comment.length > 65535)
    throw new RangeError('Invalid ZIP comment');
  const encoded = strToU8(comment);
  if (encoded.length > 65535) throw new RangeError('Invalid ZIP comment');
  return {
    level: (level === -1 ? 6 : level) as NonNullable<DeflateOptions['level']>,
    // ExcelJS uses uncompressed DEFLATE for level zero with forced ZIP64.
    // Explicit STORE takes precedence in both formats.
    store: store || (!forceZip64 && level === 0),
    native,
    forceZip64,
    comment: encoded,
  };
}

// fflate 0.8.4 marks streamed local headers with the descriptor flag but omits
// it in the final directory. Keep strict readers enabled and correct our own
// generated directory only. Verify the layout in case the encoder changes.
function finishDirectory(
  directory: Uint8Array,
  count: number,
  start: number,
  { comment, forceZip64 }: ReturnType<typeof zipOptions>,
) {
  const view = new DataView(directory.buffer, directory.byteOffset, directory.byteLength);
  let offset = 0;
  for (let i = 0; i < count; i++) {
    if (view.getUint32(offset, true) !== 0x02014b50)
      throw new Error('Unexpected ZIP directory layout');
    view.setUint16(offset + 8, view.getUint16(offset + 8, true) | 8, true);
    offset +=
      46 +
      view.getUint16(offset + 28, true) +
      view.getUint16(offset + 30, true) +
      view.getUint16(offset + 32, true);
  }
  if (
    offset + 22 !== directory.length ||
    view.getUint32(offset, true) !== 0x06054b50 ||
    view.getUint16(offset + 10, true) !== count ||
    view.getUint32(offset + 12, true) !== offset ||
    view.getUint32(offset + 16, true) !== start
  )
    throw new Error('Unexpected ZIP end record');
  if (!forceZip64 && !comment.length) return directory;

  // APPNOTE 4.3.14–16. Forcing the two ZIP64 records doesn't change the
  // individual entries or lift the classic size limits on this writer.
  const classic = offset + (forceZip64 ? 56 + 20 : 0);
  const output = new Uint8Array(classic + 22 + comment.length);
  output.set(directory.subarray(0, offset));
  output.set(directory.subarray(offset), classic);
  const footer = new DataView(output.buffer);
  if (forceZip64) {
    footer.setUint32(offset, 0x06064b50, true);
    footer.setBigUint64(offset + 4, 44n, true);
    footer.setUint16(offset + 12, 45, true);
    footer.setUint16(offset + 14, 45, true);
    // Single disk. Both disk numbers are zero.
    footer.setBigUint64(offset + 24, BigInt(count), true);
    footer.setBigUint64(offset + 32, BigInt(count), true);
    footer.setBigUint64(offset + 40, BigInt(offset), true);
    footer.setBigUint64(offset + 48, BigInt(start), true);
    const locator = offset + 56;
    footer.setUint32(locator, 0x07064b50, true);
    footer.setBigUint64(locator + 8, BigInt(start + offset), true);
    footer.setUint32(locator + 16, 1, true);
    // Sentinel values direct readers to the 64-bit counts, size and offset.
    output.fill(0xff, classic + 8, classic + 20);
  }
  footer.setUint16(classic + 20, comment.length, true);
  output.set(comment, classic + 22);
  return output;
}

export type Part = {
  name: string;
  bytes: Uint8Array;
  body?: AsyncIterable<Uint8Array>;
  end?: string;
};

async function* partChunks(part: Part, signal: AbortSignal) {
  let size = 0;
  function* split(data: Uint8Array) {
    size += data.length;
    if (size >= 0xffffffff) throw new RangeError('ZIP64 required');
    for (let i = 0; i < data.length; i += 65536) {
      signal.throwIfAborted();
      yield data.subarray(i, i + 65536);
    }
  }
  yield* split(part.bytes);
  if (part.body) for await (const chunk of part.body) yield* split(chunk);
  if (part.end) yield* split(strToU8(part.end));
}

export async function streamZip(
  parts: Part[],
  options: ReturnType<typeof zipOptions>,
  write: (chunk: Uint8Array) => Promise<void>,
  signal: AbortSignal,
) {
  const { level } = options;
  const pending: Uint8Array[] = [];
  let bytes = 0;
  if (parts.length >= 65535) throw new RangeError('ZIP64 required');
  const archive = new Zip((error, chunk, final) => {
    if (error) throw error;
    const output = final ? finishDirectory(chunk, parts.length, bytes, options) : chunk;
    bytes += output.length;
    if (bytes >= 0xffffffff) throw new RangeError('ZIP64 required');
    if (output.length) pending.push(output);
  });
  async function flush() {
    for (const chunk of pending) {
      signal.throwIfAborted();
      await write(chunk);
    }
    pending.length = 0;
  }
  try {
    for (const part of parts) {
      signal.throwIfAborted();
      const mtime = new Date(2000, 0, 1);
      const chunks = partChunks(part, signal);
      if (options.native && !options.store) {
        // fflate supplies the headers and descriptor. Supply compressed bytes
        // as they arrive and finish only once the CRC and size are known.
        const entry: ZipInputFile = { filename: part.name, mtime, compression: 8, size: 0, crc: 0 };
        archive.add(entry);
        const result = await deflateRaw(chunks, options.native, signal, async (chunk) => {
          entry.ondata!(null, chunk, false);
          await flush();
        });
        entry.crc = result.crc;
        entry.size = result.size;
        entry.ondata!(null, new Uint8Array(), true);
      } else {
        const entry = options.store
          ? new ZipPassThrough(part.name)
          : new ZipDeflate(part.name, { level });
        entry.mtime = mtime;
        archive.add(entry);
        for await (const chunk of chunks) {
          entry.push(chunk);
          await flush();
        }
        entry.push(new Uint8Array(), true);
      }
      await flush();
    }
    archive.end();
    await flush();
  } catch (error) {
    archive.terminate();
    throw error;
  }
}
