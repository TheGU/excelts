import { ReaderEvents } from '#file';

type Name = string | symbol;
type Args<E, K> = K extends keyof E ? (E[K] extends void ? [] : [value: E[K]]) : unknown[];
type Handler<T, E, K> = (this: T, ...args: Args<E, K>) => void;
// Reflected callbacks act as methods of their receiver. Method syntax lets
// a reader with a more specific XML source widen to a general reader.
// Registration still checks supplied handlers as strict functions.
type Listener<T, E, K> = { invoke(this: T, ...args: Args<E, K>): void }['invoke'];
type RawListener<T, E, K> = Listener<T, E, K> & { listener?: Listener<T, E, K> };
const emitters = new WeakMap<object, InstanceType<typeof ReaderEvents>>();
const originals = new WeakMap<Function, Function>();

// A Worksheet is frozen by its base constructor. Keep mutable Node state off
// the public object, but invoke each callback with the reader as its receiver.
export function initializeEvents(owner: object) {
  const events = new ReaderEvents();
  // Node looks up the optional rejection hook when the listener rejects.
  // Forward late assignments and subclass methods, preserving its fallback
  // to the monitored error event when the public handle has no hook.
  const symbol = ReaderEvents.captureRejectionSymbol;
  Object.defineProperty(events, symbol, {
    get() {
      const hook = Reflect.get(owner, symbol);
      return typeof hook === 'function' ? hook.bind(owner) : undefined;
    },
  });
  emitters.set(owner, events);
}
function emitter(owner: object) {
  const events = emitters.get(owner);
  if (!events) throw new TypeError('Invalid stream event receiver');
  return events;
}

function register<T extends object>(
  owner: T,
  name: Name,
  listener: Function,
  prepend: boolean,
  once: boolean,
) {
  if (typeof listener !== 'function') throw new TypeError('Expected a listener function');
  const events = emitter(owner);
  let fired = false;
  function invoke(...args: unknown[]) {
    if (once) {
      if (fired) return;
      fired = true;
      events.removeListener(name, invoke);
    }
    return Reflect.apply(listener, owner, args);
  }
  // Node uses .listener to match removals and to expose the original function
  // to listeners(), newListener and removeListener. Only once wrappers are public.
  invoke.listener = listener;
  if (!once) originals.set(invoke, listener);
  if (prepend) events.prependListener(name, invoke);
  else events.on(name, invoke);
  return owner;
}

export class StreamEvents<E extends object> {
  constructor() {
    initializeEvents(this);
  }
  on<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return register(this, name, fn, false, false);
  }
  addListener<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return this.on(name, fn);
  }
  once<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return register(this, name, fn, false, true);
  }
  prependListener<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return register(this, name, fn, true, false);
  }
  prependOnceListener<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return register(this, name, fn, true, true);
  }
  removeListener<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    emitter(this).removeListener(name, fn);
    return this;
  }
  off<K extends Name>(name: K, fn: Handler<this, E, K>): this {
    return this.removeListener(name, fn);
  }
  removeAllListeners(name?: Name): this {
    if (arguments.length) emitter(this).removeAllListeners(name);
    else emitter(this).removeAllListeners();
    return this;
  }
  listeners<K extends Name>(name: K): Listener<this, E, K>[] {
    return emitter(this).listeners(name) as Listener<this, E, K>[];
  }
  rawListeners<K extends Name>(name: K) {
    return emitter(this)
      .rawListeners(name)
      .map((fn) => originals.get(fn) ?? fn) as RawListener<this, E, K>[];
  }
  listenerCount<K extends Name>(name: K, fn?: Handler<this, E, K>): number {
    return emitter(this).listenerCount(name, fn);
  }
  /** @internal Node's static getMaxListeners reads this field directly.
   * Forward it so even a frozen worksheet reflects the delegated emitter. */
  get _maxListeners(): number {
    return this.getMaxListeners();
  }
  getMaxListeners(): number {
    return emitter(this).getMaxListeners();
  }
  setMaxListeners(limit: number): this {
    emitter(this).setMaxListeners(limit);
    return this;
  }
  eventNames(): Name[] {
    return emitter(this).eventNames();
  }
  emit<K extends Name>(name: K, ...args: Args<E, K>): boolean {
    return emitter(this).emit(name, ...args);
  }
}

// WorkbookReader and WorksheetReader inherit from the workbook and worksheet implementations.
// Share only the methods, leaving plain document handles unchanged.
export function installEvents(prototype: object) {
  for (const name of Object.getOwnPropertyNames(StreamEvents.prototype)) {
    if (name === 'constructor') continue;
    Object.defineProperty(
      prototype,
      name,
      Object.getOwnPropertyDescriptor(StreamEvents.prototype, name)!,
    );
  }
}
