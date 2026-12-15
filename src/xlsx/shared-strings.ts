import type { CellRichTextValue, RichText } from '../core/value.js';
import { declaration, escapeText, escapeAttribute, spreadsheet } from './xml.js';

function runXml({ text, font }: RichText): string {
  const properties = font
    ? [
        font.name !== undefined ? `<rFont val="${escapeAttribute(font.name)}"/>` : '',
        font.bold ? '<b/>' : '',
        font.italic ? '<i/>' : '',
        font.color ? `<color rgb="${font.color.argb}"/>` : '',
        font.size !== undefined ? `<sz val="${font.size}"/>` : '',
        font.underline ? '<u/>' : '',
      ].join('')
    : '';
  return (
    '<r>' +
    (properties ? '<rPr>' + properties + '</rPr>' : '') +
    `<t xml:space="preserve">${escapeText(text)}</t></r>`
  );
}

/** One table per export. Plain values and formatted runs have distinct XML keys. */
export class SharedStrings {
  readonly #indices = new Map<string, number>();
  #count = 0;

  indexOf(value: string | CellRichTextValue): number {
    this.#count++;
    const key =
      typeof value === 'string'
        ? `<t xml:space="preserve">${escapeText(value)}</t>`
        : value.richText.map(runXml).join('');
    const existing = this.#indices.get(key);
    if (existing !== undefined) return existing;
    const index = this.#indices.size;
    this.#indices.set(key, index);
    return index;
  }

  toXml(): string {
    const entries = Array.from(this.#indices.keys(), (xml) => `<si>${xml}</si>`);
    return `${declaration}<sst xmlns="${spreadsheet}" count="${this.#count}" uniqueCount="${entries.length}">${entries.join('')}</sst>`;
  }
}
