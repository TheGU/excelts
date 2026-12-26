// The part of Node's EventEmitter that the streaming reader and writer use.
type Name = string | symbol;
interface Listener {
  (...args: unknown[]): unknown;
  /** The function that a caller added, under a wrapper. */
  listener?: Function;
}
const original = (fn: Listener) => fn.listener ?? fn;

export class ReaderEvents {
  static readonly captureRejectionSymbol = Symbol.for('nodejs.rejection');
  // An array is replaced on change, so that emit keeps the list it started with.
  readonly #listeners = new Map<Name, readonly Listener[]>();
  #max = 10;

  on(name: Name, listener: Listener): this {
    return this.#add(name, listener, false);
  }
  once(name: Name, listener: Listener): this {
    const wrapper: Listener = (...args) => {
      this.removeListener(name, wrapper);
      return Reflect.apply(listener, this, args);
    };
    wrapper.listener = listener;
    return this.#add(name, wrapper, false);
  }
  prependListener(name: Name, listener: Listener): this {
    return this.#add(name, listener, true);
  }
  #add(name: Name, listener: Listener, first: boolean): this {
    // Announced before the change, as in Node.
    if (this.#listeners.has('newListener')) this.emit('newListener', name, original(listener));
    const list = this.#listeners.get(name) ?? [];
    this.#listeners.set(name, first ? [listener, ...list] : [...list, listener]);
    return this;
  }
  removeListener(name: Name, listener: Function): this {
    const list = this.#listeners.get(name) ?? [];
    // The latest one goes first.
    const at = list.findLastIndex((fn) => fn === listener || fn.listener === listener);
    if (at < 0) return this;
    const [removed] = list.slice(at, at + 1);
    if (list.length === 1) this.#listeners.delete(name);
    else this.#listeners.set(name, list.toSpliced(at, 1));
    if (this.#listeners.has('removeListener'))
      this.emit('removeListener', name, original(removed!));
    return this;
  }
  removeAllListeners(name?: Name): this {
    if (arguments.length === 0) {
      // The listeners of removals hear about all others first.
      for (const each of [...this.#listeners.keys()])
        if (each !== 'removeListener') this.removeAllListeners(each);
      this.removeAllListeners('removeListener');
      this.#listeners.clear();
      return this;
    }
    for (const listener of [...(this.#listeners.get(name!) ?? [])].reverse())
      this.removeListener(name!, listener);
    return this;
  }
  emit(name: Name, ...args: unknown[]): boolean {
    const list = this.#listeners.get(name);
    if (!list) {
      if (name !== 'error') return false;
      const [error] = args;
      // An error of another realm fails instanceof.
      throw error instanceof Error || Object.prototype.toString.call(error) === '[object Error]'
        ? error
        : new Error(`Unhandled error. (${String(error)})`, { cause: error });
    }
    for (const listener of list) Reflect.apply(listener, this, args);
    return true;
  }
  listeners(name: Name): Function[] {
    return (this.#listeners.get(name) ?? []).map(original);
  }
  rawListeners(name: Name): Listener[] {
    return [...(this.#listeners.get(name) ?? [])];
  }
  listenerCount(name: Name, listener?: Function): number {
    const list = this.#listeners.get(name) ?? [];
    if (!listener) return list.length;
    return list.filter((fn) => fn === listener || fn.listener === listener).length;
  }
  eventNames(): Name[] {
    return [...this.#listeners.keys()];
  }
  getMaxListeners(): number {
    return this.#max;
  }
  setMaxListeners(limit: number): this {
    if (typeof limit !== 'number' || !(limit >= 0)) throw new RangeError('Invalid listener limit');
    this.#max = limit;
    return this;
  }
}
