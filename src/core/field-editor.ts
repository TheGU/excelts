import { type CellStyle, type Font, copyStyle, withStyleField } from './style.js';

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
// Accept read-only arrays of gradient stops while exposing editable entries.
type Live<T> = T extends readonly (infer Entry)[]
  ? readonly Live<Entry>[]
  : T extends object
    ? { -readonly [K in keyof T]: Live<T[K]> }
    : T;
export type EditableFont = Live<Font>;
export type EditableStyle = Live<CellStyle>;

// Direct property writes need no accessor object. Only create the public view
// when someone requests it, and keep its enumerable fields in sync thereafter.
export class FieldEditor<T extends object> {
  #view: Mutable<T> | undefined;
  constructor(
    protected current: T,
    private readonly keys: readonly (keyof T)[],
    private readonly update: <K extends keyof T>(source: T, key: K, value: T[K]) => T,
  ) {}
  get snapshot() {
    return this.current;
  }
  protected read(key: keyof T) {
    return this.current[key];
  }
  set<K extends keyof T>(key: K, value: T[K]) {
    const next = this.update(this.current, key, value);
    if (this.#view && !Object.prototype.propertyIsEnumerable.call(this.#view, key))
      Object.defineProperty(this.#view, key, { enumerable: true, configurable: false });
    this.current = next;
  }
  get view(): Mutable<T> {
    if (this.#view) return this.#view;
    const view = {} as Mutable<T>;
    for (const key of this.keys) {
      const present = this.current[key] !== undefined;
      Object.defineProperty(view, key, {
        enumerable: present,
        configurable: !present,
        get: () => this.read(key),
        set: (value: T[typeof key]) => this.set(key, value),
      });
    }
    return (this.#view = Object.preventExtensions(view));
  }
}

const styleKeys = ['font', 'numFmt', 'alignment', 'fill', 'border', 'protection'] as const;
export class StyleEditor extends FieldEditor<CellStyle> {
  #live: Mutable<CellStyle> | undefined;
  constructor(style: CellStyle, live?: Mutable<CellStyle>) {
    super(style, styleKeys, withStyleField);
    this.#live = live;
  }
  // A direct assignment keeps the caller's reference. When the starting
  // record is frozen, copy only the requested field on first public access.
  override read<K extends keyof CellStyle>(key: K): EditableStyle[K] {
    const value = this.current[key];
    if (key === 'numFmt' || value === undefined) return value as EditableStyle[K];
    const live = (this.#live ??= {});
    return (live[key] ??= structuredClone(value)) as EditableStyle[K];
  }
  override set<K extends keyof CellStyle>(key: K, value: CellStyle[K]) {
    super.set(key, value);
    if (key !== 'numFmt') (this.#live ??= {})[key] = value;
  }
  override get snapshot() {
    // Revalidate all caller-owned inputs together at the point of capture.
    return this.#live ? copyStyle({ ...this.current, ...this.#live }) : this.current;
  }
}
