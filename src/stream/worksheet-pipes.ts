import { createOutput, outputBytes } from '#file';
import { writableOutput, type ByteSink } from '../platform/streams.js';

interface Copy {
  start: number;
  output: ReturnType<typeof createOutput>;
}

// The public worksheet stream only registers sinks. The package writer
// supplies the bytes of the worksheet part as they go into the archive.
export class WorksheetPipes {
  readonly #copies = new Map<ByteSink, Copy>();

  /** Copy the worksheet part from this position on. */
  attach(destination: ByteSink, start: number, abort: (error: Error) => void) {
    if (this.#copies.has(destination)) return;
    const output = createOutput(writableOutput(destination), undefined, abort);
    this.#copies.set(destination, { start, output });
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

  // Wait for every active sink before the archive takes the same bytes.
  async *forward(chunks: AsyncIterable<Uint8Array>) {
    let position = 0;
    for await (const chunk of chunks) {
      // A write callback may detach its own destination or a later one.
      const pending = [];
      for (const { start, output } of this.#copies.values()) {
        if (start >= position + chunk.length) continue;
        const bytes = chunk.subarray(Math.max(0, start - position));
        pending.push(output.write(outputBytes(Uint8Array.from(bytes))));
      }
      await Promise.all(pending);
      position += chunk.length;
      yield chunk;
    }
    await Promise.all(Array.from(this.#copies.values(), ({ output }) => output.finish()));
    this.#copies.clear();
  }
}
