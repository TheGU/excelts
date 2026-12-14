import { declaration, escapeAttribute, spreadsheet } from './xml.js';

const builtins = new Map<string, number>([
  ['General', 0],
  ['0', 1],
  ['0.00', 2],
  ['#,##0', 3],
  ['#,##0.00', 4],
  ['0%', 9],
  ['0.00%', 10],
  ['0.00E+00', 11],
  ['# ?/?', 12],
  ['# ??/??', 13],
  ['mm-dd-yy', 14],
  ['d-mmm-yy', 15],
  ['d-mmm', 16],
  ['mmm-yy', 17],
  ['h:mm AM/PM', 18],
  ['h:mm:ss AM/PM', 19],
  ['h:mm', 20],
  ['h:mm:ss', 21],
  ['m/d/yy h:mm', 22],
  ['@', 49],
]);

/** Per-archive tables. Excel reserves format IDs below 164. */
export class Styles {
  readonly #custom = new Map<string, number>();
  readonly #formats = new Map<number, number>([[0, 0]]);

  indexOf(format: string | undefined): number {
    if (!format) return 0;
    let id = builtins.get(format) ?? this.#custom.get(format);
    if (id === undefined) {
      id = 164 + this.#custom.size;
      this.#custom.set(format, id);
    }
    const index = this.#formats.get(id) ?? this.#formats.size;
    this.#formats.set(id, index);
    return index;
  }

  toXml(): string {
    const custom = Array.from(
      this.#custom,
      ([code, id]) => `<numFmt numFmtId="${id}" formatCode="${escapeAttribute(code)}"/>`,
    );
    const formats = Array.from(
      this.#formats.keys(),
      (id) =>
        `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`,
    );
    return [
      declaration,
      `<styleSheet xmlns="${spreadsheet}">`,
      custom.length ? `<numFmts count="${custom.length}">${custom.join('')}</numFmts>` : '',
      '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>',
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>',
      '<borders count="1"><border/></borders>',
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>',
      `<cellXfs count="${formats.length}">${formats.join('')}</cellXfs>`,
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>',
      '</styleSheet>',
    ].join('');
  }
}
