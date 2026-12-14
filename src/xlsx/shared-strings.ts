import { declaration, escapeText, spreadsheet } from './xml.js';

/** One table per export. Empty strings get real entries, distinct from blank cells. */
export class SharedStrings {
  readonly #indices = new Map<string, number>();
  #count = 0;

  indexOf(value: string): number {
    this.#count++;
    const existing = this.#indices.get(value);
    if (existing !== undefined) return existing;
    const index = this.#indices.size;
    this.#indices.set(value, index);
    return index;
  }

  toXml(): string {
    const entries = Array.from(
      this.#indices.keys(),
      (value) => `<si><t xml:space="preserve">${escapeText(value)}</t></si>`,
    );
    return `${declaration}<sst xmlns="${spreadsheet}" count="${this.#count}" uniqueCount="${entries.length}">${entries.join('')}</sst>`;
  }
}
