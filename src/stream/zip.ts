import { Zip, ZipDeflate, ZipPassThrough, strToU8, type DeflateOptions } from 'fflate';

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

export function zipOptions(options: Partial<ArchiverZipOptions> = {}) {
  const { comment = '', store = false, zlib = {}, forceZip64 = false } = options;
  if (forceZip64 || Object.keys(zlib).some((key) => key !== 'level'))
    throw new RangeError('Unsupported ZIP64 or zlib options');
  const level = store ? 0 : (zlib.level ?? 6);
  if (!Number.isInteger(level) || level < -1 || level > 9)
    throw new RangeError('Invalid ZIP compression level');
  if (typeof comment !== 'string' || strToU8(comment).length > 65535)
    throw new RangeError('Invalid ZIP comment');
  return {
    level: (level === -1 ? 6 : level) as NonNullable<DeflateOptions['level']>,
    comment: strToU8(comment),
  };
}

// fflate 0.8.4 marks streamed local headers with the descriptor flag but omits
// it in the final directory. Keep strict readers enabled and correct our own
// generated directory only. Verify the layout in case the encoder changes.
function descriptorFlags(directory: Uint8Array, count: number) {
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
  if (offset + 22 !== directory.length || view.getUint32(offset, true) !== 0x06054b50)
    throw new Error('Unexpected ZIP end record');
}

export type Part = {
  name: string;
  bytes: Uint8Array;
  body?: AsyncIterable<Uint8Array>;
  end?: string;
};
export async function streamZip(
  parts: Part[],
  options: ReturnType<typeof zipOptions>,
  write: (chunk: Uint8Array) => Promise<void>,
  signal: AbortSignal,
) {
  const { level, comment } = options;
  const pending: Uint8Array[] = [];
  let bytes = 0;
  if (parts.length >= 65535) throw new RangeError('ZIP64 required');
  const archive = new Zip((error, chunk, final) => {
    if (error) throw error;
    if (final) descriptorFlags(chunk, parts.length);
    if (final && comment.length) {
      const output = new Uint8Array(chunk.length + comment.length);
      output.set(chunk);
      new DataView(output.buffer).setUint16(chunk.length - 2, comment.length, true);
      output.set(comment, chunk.length);
      chunk = output;
    }
    bytes += chunk.length;
    if (bytes >= 0xffffffff) throw new RangeError('ZIP64 required');
    if (chunk.length) pending.push(chunk);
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
      const entry =
        level === 0 ? new ZipPassThrough(part.name) : new ZipDeflate(part.name, { level });
      entry.mtime = new Date(2000, 0, 1);
      archive.add(entry);
      let size = 0;
      async function push(data: Uint8Array) {
        size += data.length;
        if (size >= 0xffffffff) throw new RangeError('ZIP64 required');
        for (let i = 0; i < data.length; i += 65536) {
          signal.throwIfAborted();
          entry.push(data.subarray(i, i + 65536));
          await flush();
        }
      }
      await push(part.bytes);
      if (part.body) for await (const chunk of part.body) await push(chunk);
      if (part.end) await push(strToU8(part.end));
      entry.push(new Uint8Array(), true);
      await flush();
    }
    archive.end();
    await flush();
  } catch (error) {
    archive.terminate();
    throw error;
  }
}
