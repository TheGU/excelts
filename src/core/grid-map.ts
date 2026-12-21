// Public walks observe new positions inside the initial bounds. Keep a separate
// queue for each nested walk, without maintaining an index between walks.
export class GridMap<T> extends Map<number, T> {
  #onAdd: ((key: number) => void) | undefined;

  override set(key: number, value: T): this {
    if (this.#onAdd && !this.has(key)) this.#onAdd(key);
    return super.set(key, value);
  }

  // Spans are sorted disjoint intervals of lazy merge followers. An allocated
  // position inside a span is visited once, whether it was added before or
  // during a callback. Ordinary deleted positions are skipped.
  *positions(spans: readonly { start: number; end: number }[], after = 0) {
    const keys = [...this.keys()].sort((a, b) => a - b);
    const last = Math.max(keys.at(-1) ?? 0, spans.at(-1)?.end ?? 0);
    const pending: number[] = [];
    let dirty = false;
    const outer = this.#onAdd;
    this.#onAdd = (key) => {
      outer?.(key);
      if (key > after && key <= last) {
        pending.push(key);
        dirty = true;
      }
    };
    try {
      let i = 0,
        j = 0;
      while (after < last) {
        if (dirty) {
          if (pending.length > 1) pending.sort((a, b) => b - a);
          dirty = false;
        }
        while (pending.length && pending.at(-1)! <= after) pending.pop();
        while (i < keys.length && keys[i]! <= after) i++;
        while (j < spans.length && spans[j]!.end <= after) j++;
        const span = spans[j];
        const follower = span ? Math.max(span.start, after + 1) : Infinity;
        after = Math.min(keys[i] ?? Infinity, pending.at(-1) ?? Infinity, follower);
        if (after === follower || this.has(after)) yield after;
      }
    } finally {
      this.#onAdd = outer;
    }
  }
}
