import { fontProperties } from './font.js';
import type { CellRichTextValue, RichText } from '../core/value.js';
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

/** One table per export. Plain values and formatted runs have distinct XML keys. */
export class SharedStrings {
  readonly #indices = new Map<string, number>();
  #totalRefs = 0;

  get count(): number {
    return this.#indices.size;
  }

  indexOf(value: string | CellRichTextValue): number {
    this.#totalRefs++;
    const key = stringXml(value);
    const existing = this.#indices.get(key);
    if (existing !== undefined) return existing;
    const index = this.#indices.size;
    this.#indices.set(key, index);
    return index;
  }

  toXml(): string {
    const entries = Array.from(this.#indices.keys(), (xml) => `<si>${xml}</si>`);
    return `${declaration}<sst xmlns="${spreadsheet}" count="${this.#totalRefs}" uniqueCount="${entries.length}">${entries.join('')}</sst>`;
  }
}
