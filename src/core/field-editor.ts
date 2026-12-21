import { type CellStyle, withStyleField } from './style.js';

export type EditableStyle = { -readonly [K in keyof CellStyle]: CellStyle[K] };

// Only public access needs an editor. Whole replacements detach old views,
// while individual field writes validate a new snapshot before installing it.
export class FieldEditor<T extends object> {
  readonly view = {} as { -readonly [K in keyof T]: T[K] };
  constructor(
    public snapshot: T,
    keys: readonly (keyof T)[],
    update: <K extends keyof T>(source: T, key: K, value: T[K]) => T,
  ) {
    for (const key of keys) {
      let present = snapshot[key] !== undefined;
      Object.defineProperty(this.view, key, {
        enumerable: present,
        configurable: !present,
        get: () => this.snapshot[key],
        set: (value: T[typeof key]) => {
          const next = update(this.snapshot, key, value);
          if (!present) {
            Object.defineProperty(this.view, key, { enumerable: true, configurable: false });
            present = true;
          }
          this.snapshot = next;
        },
      });
    }
    Object.preventExtensions(this.view);
  }
}

export class StyleEditor extends FieldEditor<CellStyle> {
  constructor(style: CellStyle) {
    super(style, ['font', 'numFmt', 'alignment', 'fill', 'border', 'protection'], withStyleField);
  }
}
