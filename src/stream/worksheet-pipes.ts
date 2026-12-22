import { createOutput, outputBytes } from '#file';
import { writableOutput, type ByteSink } from '../platform/streams.js';
import type { Part } from './zip.js';

interface Copy {
  start: number;
  origin: 'worksheet' | 'columns' | 'rows';
  output: ReturnType<typeof createOutput>;
}

// The public worksheet stream only registers sinks. The package writer
// supplies the finalized part, including its dimension and relationships.
export class WorksheetPipes {
  readonly #copies = new Map<ByteSink, Copy>();

  #origin: Copy['origin'] = 'worksheet';
  #adjustment = 0;
  constructor(private readonly blockSize: number) {}

  // A flush establishes a new boundary. Translate it to the validated
  // row spool, since raw fragments and final headers may change length.
  reset(offset: number, rowBytes: number | undefined) {
    this.#origin = rowBytes === undefined ? 'columns' : 'rows';
    this.#adjustment = (rowBytes ?? 0) - offset;
  }

  attach(destination: ByteSink, start: number, abort: (error: Error) => void) {
    if (this.#copies.has(destination)) return;
    const output = createOutput(writableOutput(destination), undefined, abort);
    this.#copies.set(destination, {
      start: start + this.#adjustment,
      origin: this.#origin,
      output,
    });
  }

  detach(destination: ByteSink) {
    const copy = this.#copies.get(destination);
    this.#copies.delete(destination);
    copy?.output.detach();
  }

  dispose(error?: Error) {
    for (const { output } of this.#copies.values()) {
      if (error) output.abort(error);
      else output.detach();
    }
    this.#copies.clear();
  }

  observe(part: Part, columnsXml: string) {
    if (!this.#copies.size) return part;
    let columnsStart: number | undefined;
    for (const copy of this.#copies.values()) {
      if (copy.origin === 'rows') copy.start += part.bytes.length;
      if (copy.origin === 'columns') {
        columnsStart ??=
          part.bytes.length - new TextEncoder().encode(columnsXml + '<sheetData>').length;
        copy.start += columnsStart;
      }
    }
    part.observe = (chunks) => this.#forward(chunks);
    return part;
  }

  async #send(bytes: Uint8Array, position: number) {
    // A write callback may detach its own destination or a later one.
    const pending = [];
    for (const { start, output } of this.#copies.values()) {
      if (start >= position + bytes.length) continue;
      const slice = bytes.subarray(Math.max(0, start - position));
      pending.push(output.write(outputBytes(Uint8Array.from(slice))));
    }
    await Promise.all(pending);
  }

  async *#forward(chunks: AsyncIterable<Uint8Array>) {
    // Rebatch the header, row spool and footer independently of compressor
    // chunk sizes. Wait for every active sink before reusing the block.
    const block = new Uint8Array(this.blockSize);
    let used = 0;
    let position = 0;
    for await (const chunk of chunks) {
      let offset = 0;
      while (offset < chunk.length && this.#copies.size) {
        const size = Math.min(block.length - used, chunk.length - offset);
        block.set(chunk.subarray(offset, offset + size), used);
        used += size;
        offset += size;
        if (used === block.length) {
          await this.#send(block, position);
          position += used;
          used = 0;
        }
      }
      yield chunk;
    }
    if (used) await this.#send(block.subarray(0, used), position);
    await Promise.all(Array.from(this.#copies.values(), ({ output }) => output.finish()));
    this.#copies.clear();
  }
}
