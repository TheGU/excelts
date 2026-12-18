import { ReaderEvents } from '#file';

// Keep Node's error-event semantics and avoid exposing Node types in declarations.
export class Listeners<Events extends object> {
  readonly #events = new ReaderEvents();
  add<K extends keyof Events & string>(
    name: K,
    listener: (event: Events[K]) => void,
    once = false,
  ) {
    if (once) this.#events.once(name, listener);
    else this.#events.on(name, listener);
  }
  off<K extends keyof Events & string>(name: K, listener: (event: Events[K]) => void) {
    this.#events.removeListener(name, listener);
  }
  emit<K extends keyof Events & string>(name: K, event: Events[K]) {
    return this.#events.emit(name, event);
  }
}
