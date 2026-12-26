import {
  type CellStyle,
  type Font,
  type StylePatch,
  type StyleCopies,
  styleKeys,
  defaultStyle,
  checkedStyle,
  copyStyle,
  isSnapshot,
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
    return (this.#view ??= this.open());
  }
  protected open(): Mutable<T> {
    const view = {} as Mutable<T>;
    const editor = this;
    for (const key of this.keys) {
      const present = this.current[key] !== undefined;
      Object.defineProperty(view, key, {
        enumerable: present,
        configurable: !present,
        get: () => this.read(key),
        // Object.create(cell.style) starts a new style, as with the plain
        // objects of ExcelJS. Its writes must not reach the inherited one.
        set(value: T[typeof key]) {
          if (!Object.prototype.isPrototypeOf.call(view, this)) editor.set(key, value);
          else
            Object.defineProperty(this, key, {
              value,
              writable: true,
              enumerable: true,
              configurable: true,
            });
        },
      });
    }
    return view;
  }
}

// Read only supported fields, once, including non-enumerable accessors.
export function styleFields(input: CellStyle): CellStyle {
  const { numFmt, font, alignment, protection, border, fill } = input;
  return { numFmt, font, alignment, protection, border, fill };
}

// Two different formats can point to the same workbook component. These
// slots hold only the editable copy, allocated on its first public read.
type ComponentLinks = { -readonly [K in keyof CellStyle]?: { value?: CellStyle[K] } | undefined };

// The caller can assign one style object to several cells. They all get the
// editor of that object, so its holder count covers each of them. The view of
// an editor points back to it, which costs less than an entry per view.
const editors = new WeakMap<object, StyleEditor>();
const owner = Symbol('style');
const viewOwner = (style: object): StyleEditor | undefined => Reflect.get(style, owner);

export class StyleEditor extends FieldEditor<CellStyle> {
  #live: Mutable<CellStyle> | undefined;
  #assigned: Mutable<CellStyle> | undefined;
  // The cells, rows, columns and merges with this style. A removed one can still
  // count, which only makes a setter copy the style. The number is never too low.
  #holders = 0;
  #displaced = false;

  // Internal snapshots are already validated. Public assignments retain the
  // original object, including additions or deletions made outside ExcelTS.
  static assign(input: CellStyle): CellStyle | StyleEditor {
    // ExcelJS writes no format for a falsy style, as in `bold && style`.
    if (!input) return defaultStyle;
    if (typeof input !== 'object' || Array.isArray(input))
      throw new TypeError('Expected a style object');
    if (isSnapshot(input)) return input;
    // Keep only the live input. A validated copy from assignment would
    // become stale and retain duplicate gradient arrays per sharing cell.
    checkedStyle(input);
    const view = viewOwner(input);
    if (view?.identity === input) return view;
    const known = editors.get(input);
    if (known) return known;
    // A style made by Object.create or a proxy still reads the fields of its source.
    const parent: object | null = Object.getPrototypeOf(input);
    ((parent && parent !== Object.prototype && editors.get(parent)) || view)?.hold();
    return StyleEditor.fromLive(input);
  }
  /** @internal Bind a checked, editable record from a detached model. */
  static fromLive(input: CellStyle): StyleEditor {
    const editor = new StyleEditor(defaultStyle);
    editor.#assigned = input;
    editors.set(input, editor);
    return editor;
  }
  /** @internal */
  get holders(): number {
    return this.#holders;
  }
  /** @internal */
  hold(): void {
    this.#holders++;
  }
  /** @internal */
  release(): void {
    if (!this.#displaced) this.#holders--;
  }
  /** @internal A splice moved a cell, whose former handle can still write here but
   * does not count. Keep the number from now on, so that the last holder left
   * is never mistaken for the moved cell. */
  displace(): void {
    this.#displaced = true;
  }
  /** @internal A separate style with the same component objects, as in { ...style }. */
  fork(): StyleEditor {
    const assigned = this.#assigned;
    if (assigned) {
      const copy = { ...assigned };
      for (const key of styleKeys)
        if (assigned[key] !== undefined) Reflect.set(copy, key, assigned[key]);
      return StyleEditor.fromLive(copy);
    }
    // Link the components that nobody has read yet without copying them.
    const links = (this.links ??= {});
    for (const key of styleKeys)
      if (key !== 'numFmt' && this.current[key] && !this.#live?.[key]) links[key] ??= {};
    return new StyleEditor(this.current, this.#live && { ...this.#live }, { ...links });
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
  protected override open() {
    return Object.preventExtensions(Object.defineProperty(super.open(), owner, { value: this }));
  }
  constructor(
    style: CellStyle,
    live?: Mutable<CellStyle>,
    private links?: ComponentLinks,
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
    if (this.links?.[key]) this.links[key] = undefined;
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
      if (this.links?.[key]) this.links[key] = undefined;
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
    const alignment = this.links?.alignment?.value;
    const protection = this.links?.protection?.value;
    if (!this.#live && !font && !fill && !border && !alignment && !protection) return this.current;
    return copyStyle(
      {
        ...this.current,
        ...this.#live,
        ...(font && { font }),
        ...(fill && { fill }),
        ...(border && { border }),
        ...(alignment && { alignment }),
        ...(protection && { protection }),
      },
      retainedFormatId(this.current),
      copies,
    );
  }
}

/** The style of a merge. Its cells point to one link, so that a setter on any
 * of them reaches all of them. The link is a single holder of the editor. */
export class StyleLink {
  #editor: StyleEditor;
  constructor(editor: StyleEditor) {
    this.#editor = editor;
    editor.hold();
  }
  get editor(): StyleEditor {
    return this.#editor;
  }
  set editor(editor: StyleEditor) {
    if (editor === this.#editor) return;
    editor.hold();
    this.#editor.release();
    this.#editor = editor;
  }
}

// A row or column setter covers many cells. Those with a common style still
// share one afterwards. Its former object stays if nothing else uses it.
export class StyleChange<K extends keyof CellStyle> {
  readonly #links = new Set<StyleLink>();
  readonly #covered = new Map<StyleEditor, number>();
  readonly #results = new Map<StyleEditor, StyleEditor>();
  constructor(
    private readonly key: K,
    private readonly value: CellStyle[K],
  ) {
    // Reject the value before the caller touches any cell.
    copyStyle({ [key]: value });
  }
  /** Count a holder that the change will reach. */
  cover(style: CellStyle | StyleEditor | StyleLink): void {
    if (style instanceof StyleLink) {
      if (this.#links.has(style)) return;
      this.#links.add(style);
      style = style.editor;
    }
    if (style instanceof StyleEditor && style.holders > 1)
      this.#covered.set(style, (this.#covered.get(style) ?? 0) + 1);
  }
  /** Change a merge once, however many of its cells are covered. */
  link(link: StyleLink): void {
    if (this.#links.delete(link)) link.editor = this.editor(link.editor);
  }
  style(style: CellStyle | StyleEditor): CellStyle | StyleEditor {
    if (style instanceof StyleEditor) return this.editor(style);
    if (this.key === 'numFmt') return withStyleField(style, this.key, this.value);
    return this.editor(new StyleEditor(style));
  }
  /** An axis exposes a cleared field even when nobody has read its style yet. */
  editor(editor: StyleEditor, exposeClear = false): StyleEditor {
    let result = this.#results.get(editor);
    if (result) return result;
    const covered = this.#covered.get(editor);
    result = covered === undefined || covered === editor.holders ? editor : editor.fork();
    if (exposeClear) void result.view;
    result.set(this.key, this.value);
    if (covered !== undefined) this.#results.set(editor, result);
    return result;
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
