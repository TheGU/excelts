import { type CellStyle, type Color, type Font, withStyleField } from './style.js';

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
export type EditableFont = Omit<Mutable<Font>, 'color'> & { color?: Mutable<Color> };
export type EditableStyle = Omit<Mutable<CellStyle>, 'font'> & { font?: EditableFont | undefined };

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
  #font: EditableFont | undefined;
  constructor(style: CellStyle, font?: EditableFont) {
    super(style, styleKeys, withStyleField);
    this.#font = font;
  }
  // ExcelJS shares directly assigned fonts, including edits made by the
  // caller. Only expose a private copy when starting from a frozen snapshot.
  readFont(): EditableFont | undefined {
    const font = this.current.font;
    if (!font) return undefined;
    return (this.#font ??= { ...font, ...(font.color && { color: { ...font.color } }) });
  }
  protected override read(key: keyof CellStyle) {
    return key === 'font' ? this.readFont() : super.read(key);
  }
  override set<K extends keyof CellStyle>(key: K, value: CellStyle[K]) {
    super.set(key, value);
    if (key === 'font') this.#font = value as Font | undefined;
  }
  override get snapshot() {
    // Model and serialization boundaries must revalidate the current values.
    return this.#font ? withStyleField(this.current, 'font', this.#font) : this.current;
  }
}
