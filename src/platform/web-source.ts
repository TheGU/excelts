// A ReadableStream of bytes, also one that is no async iterable or of another realm.

// A structural subset, so that no DOM types are needed.
export interface WebSource {
  getReader(): {
    read(): Promise<{ done: boolean; value?: Uint8Array | undefined }>;
    cancel(): Promise<unknown>;
    releaseLock(): void;
  };
}

export function isWebSource(input: unknown): input is WebSource {
  return (
    !!input &&
    typeof input === 'object' &&
    'getReader' in input &&
    typeof input.getReader === 'function'
  );
}

/** Returning the iterator cancels the stream, even while a read is pending. */
export function webChunks(source: WebSource): AsyncIterable<Uint8Array> {
  return {
    [Symbol.asyncIterator](): AsyncIterator<Uint8Array> {
      const reader = source.getReader();
      let open = true;
      function release() {
        if (!open) return;
        open = false;
        reader.releaseLock();
      }
      const end = { done: true, value: undefined } as const;
      return {
        async next() {
          if (!open) return end;
          const item = await reader.read();
          // The caller checks what the stream delivers.
          if (!item.done) return { done: false, value: item.value as Uint8Array };
          release();
          return end;
        },
        async return() {
          if (!open) return end;
          const cancelled = reader.cancel();
          release();
          await cancelled;
          return end;
        },
      };
    },
  };
}
