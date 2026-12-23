import { fontProperties } from './font.js';
import { readOnlyView } from '../core/collection-view.js';
import { snapshotValue, type CellRichTextValue, type RichText } from '../core/value.js';
import { declaration, escapeText, spreadsheet } from './xml.js';

export function runXml({ text, font }: RichText): string {
  const properties = font ? fontProperties(font, true) : '';
  return (
    '<r>' +
    (properties ? '<rPr>' + properties + '</rPr>' : '') +
    `<t xml:space="preserve">${escapeText(text)}</t></r>`
  );
}

export function stringXml(value: string | CellRichTextValue): string {
  return typeof value === 'string'
    ? `<t xml:space="preserve">${escapeText(value)}</t>`
    : value.richText.map(runXml).join('');
}

type Label = string | CellRichTextValue;

/** One table per export. Only formatted labels need XML as a lookup key. */
export class SharedStrings {
  readonly #plain = new Map<string, number>();
  readonly #formatted = new Map<string, number>();
  readonly #values: Label[] = [];
  #totalRefs = 0;

  get count(): number {
    return this.#values.length;
  }

  view(beforeAdd: () => void) {
    const table = this;
    const values = readOnlyView(this.#values);
    return Object.freeze({
      values,
      get count() {
        return table.count;
      },
      get totalRefs() {
        return table.#totalRefs;
      },
      getString(index: number) {
        return Number.isInteger(index) && index >= 0 && index < values.length
          ? values[index]
          : undefined;
      },
      add(value: Label) {
        const label = snapshotValue(value);
        if (
          typeof label !== 'string' &&
          !(label && typeof label === 'object' && 'richText' in label)
        )
          throw new TypeError('Expected a string or rich text');
        beforeAdd();
        return table.indexOf(label);
      },
    });
  }

  indexOf(value: Label): number {
    const indices = typeof value === 'string' ? this.#plain : this.#formatted;
    const key = typeof value === 'string' ? value : stringXml(value);
    this.#totalRefs++;
    const existing = indices.get(key);
    if (existing !== undefined) return existing;
    const index = this.#values.length;
    indices.set(key, index);
    this.#values.push(value);
    return index;
  }

  toXml(): string {
    // A zero-run label has no inline content. In the shared table ExcelJS
    // emits a plain empty string for the same label.
    const entries = this.#values.map((value) => `<si>${stringXml(value) || '<t/>'}</si>`);
    return `${declaration}<sst xmlns="${spreadsheet}" count="${this.#totalRefs}" uniqueCount="${entries.length}">${entries.join('')}</sst>`;
  }
}
