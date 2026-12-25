import {
  type CellStyle,
  type Font,
  type StylePatch,
  type StyleCopies,
  styleKeys,
  defaultStyle,
  copyStyle,
  retainedFormatId,
  withStyleField,
} from './style.js';

type Mutable<T> = { -readonly [K in keyof T]: T[K] };
// Public style records expose live nested colors and gradient stop arrays.
// Setters continue to accept the read-only input shapes from style.ts.
export type Editable<T, ReadonlyArrays extends boolean = false> = T extends readonly (infer Entry)[]
  ? ReadonlyArrays extends true
    ? readonly Editable<Entry>[]
    : Editable<Entry>[]
  : T extends object
    ? { -readonly [K in keyof T]: Editable<T[K], ReadonlyArrays> }
    : T;
export type StyleInput = Editable<CellStyle, true>;
export type EditableFont = Editable<Font>;
export type EditableStyle = Editable<CellStyle>;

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
    this.expose(key);
    this.current = next;
  }
  protected expose(key: keyof T) {
    if (this.#view && !Object.prototype.propertyIsEnumerable.call(this.#view, key))
      Object.defineProperty(this.#view, key, { enumerable: true, configurable: false });
  }
  protected get viewIdentity(): object {
    return this.#view ?? this;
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

// Read only supported fields, once, including non-enumerable accessors.
export function styleFields(input: CellStyle): CellStyle {
  const { numFmt, font, alignment, protection, border, fill } = input;
  return { numFmt, font, alignment, protection, border, fill };
}

// Two different formats can point to the same workbook component. These
// slots hold only the editable copy, allocated on its first public read.
type ComponentLinks = { -readonly [K in keyof CellStyle]?: { value?: CellStyle[K] } };
export class StyleEditor extends FieldEditor<CellStyle> {
  #live: Mutable<CellStyle> | undefined;
  #assigned: Mutable<CellStyle> | undefined;

  // Internal snapshots are already validated. Public assignments retain the
  // original object, including additions or deletions made outside ExcelTS.
  static assign(input: CellStyle): CellStyle | StyleEditor {
    // ExcelJS writes no format for a null style.
    if (input === null || input === undefined) return defaultStyle;
    if (typeof input !== 'object' || Array.isArray(input))
      throw new TypeError('Expected a style object');
    const snapshot = copyStyle(input);
    if (snapshot === input) return snapshot;
    // Keep only the live input. A validated copy from assignment would
    // become stale and retain duplicate gradient arrays per sharing cell.
    return StyleEditor.fromLive(input);
  }
  /** @internal Bind a checked, editable record from a detached model. */
  static fromLive(input: CellStyle): StyleEditor {
    const editor = new StyleEditor(defaultStyle);
    editor.#assigned = input;
    return editor;
  }
  // The caller can assign the same plain object or another editor's live
  // view. An unopened editor needs no public accessors merely for capture.
  get identity(): object {
    return this.#assigned ?? this.viewIdentity;
  }
  /** @internal Capture live identities before validation copies the components. */
  modelSource(copies: StyleCopies) {
    if (this.#assigned) {
      const fields = styleFields(this.#assigned);
      return { snapshot: copyStyle(fields, undefined, copies), identities: fields };
    }
    // An unopened indexed component has no editable value yet. Its shared
    // slot identifies it without forcing allocation of a public copy.
    const identities: Partial<Record<keyof CellStyle, object>> = {};
    for (const key of styleKeys) {
      if (key === 'numFmt') continue;
      const slot = this.links?.[key];
      const identity = slot?.value ?? slot ?? this.#live?.[key];
      if (identity) identities[key] = identity;
    }
    return { snapshot: this.#snapshot(copies), identities };
  }
  override get view(): EditableStyle {
    return (this.#assigned ?? super.view) as EditableStyle;
  }
  constructor(
    style: CellStyle,
    live?: Mutable<CellStyle>,
    private readonly links?: ComponentLinks,
  ) {
    super(style, styleKeys, withStyleField);
    this.#live = live;
  }
  // A direct assignment keeps the caller's reference. When the starting
  // record is frozen, copy only the requested field on first public access.
  override read<K extends keyof CellStyle>(key: K): EditableStyle[K] {
    if (this.#assigned) return this.#assigned[key] as EditableStyle[K];
    const value = this.current[key];
    if (key === 'numFmt' || value === undefined) return value as EditableStyle[K];
    const shared = this.links?.[key];
    if (shared) return (shared.value ??= structuredClone(value)) as EditableStyle[K];
    const live = (this.#live ??= {});
    return (live[key] ??= structuredClone(value)) as EditableStyle[K];
  }
  override set<K extends keyof CellStyle>(key: K, value: CellStyle[K]) {
    if (this.#assigned) {
      // Validate direct cell setters before changing the shared object.
      copyStyle({ [key]: value });
      this.#assigned[key] = value;
      return;
    }
    super.set(key, value);
    // Detach only after the replacement has passed validation.
    if (this.links) delete this.links[key];
    if (key !== 'numFmt') (this.#live ??= {})[key] = value;
  }
  /** @internal Install a validated column patch while preserving live component identities. */
  patch(patch: StylePatch): void {
    if (this.#assigned) {
      Object.assign(this.#assigned, patch.live);
      return;
    }
    this.current = patch.apply(this.current);
    for (const key of patch.keys) {
      this.expose(key);
      if (this.links) delete this.links[key];
      if (key !== 'numFmt') Reflect.set((this.#live ??= {}), key, patch.live[key]);
    }
  }
  /** @internal Accounting formats can have a retained ID without a public code. */
  get formatId() {
    return retainedFormatId(this.current);
  }
  override get snapshot() {
    return this.#snapshot();
  }
  #snapshot(copies?: StyleCopies) {
    // Revalidate all caller-owned inputs together at the point of capture.
    if (this.#assigned) return copyStyle(this.#assigned);
    // A sibling may have edited a component never read through this format.
    const font = this.links?.font?.value;
    const fill = this.links?.fill?.value;
    const border = this.links?.border?.value;
    if (!this.#live && !font && !fill && !border) return this.current;
    return copyStyle(
      {
        ...this.current,
        ...this.#live,
        ...(font && { font }),
        ...(fill && { fill }),
        ...(border && { border }),
      },
      retainedFormatId(this.current),
      copies,
    );
  }
}

// Discard the set at the end of each edit. The caller may mutate any live
// component before the next splice, including a nested gradient stop.
export class StyleValidation {
  readonly #checked = new Set<StyleEditor>();

  check(style: CellStyle | StyleEditor): void {
    if (style instanceof StyleEditor && !this.#checked.has(style)) {
      void style.snapshot;
      this.#checked.add(style);
    }
  }
}
