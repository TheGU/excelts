import type { FrozenView } from './core/views.js';
import { saveFile } from '#file';
import { Worksheet } from './core/worksheet.js';
import { writeXlsx } from './xlsx/write.js';

export class Workbook {
  readonly properties = { date1904: false };
  // Map insertion order tracks tabs independently of reusable numeric IDs.
  readonly #sheets = new Map<number, Worksheet>();

  get worksheets(): readonly Worksheet[] {
    return [...this.#sheets.values()];
  }

  addWorksheet(name?: string, options: { views?: readonly FrozenView[] } = {}): Worksheet {
    let id = 1;
    while (this.#sheets.has(id)) id++;
    const sheet = new Worksheet(id, name === undefined ? `sheet${id}` : name);
    const normalized = sheet.name.toLowerCase();
    for (const existing of this.#sheets.values()) {
      if (existing.name.toLowerCase() === normalized)
        throw new Error(`Duplicate worksheet name: ${sheet.name}`);
    }
    if (options.views) sheet.views = options.views;
    this.#sheets.set(id, sheet);
    return sheet;
  }

  removeWorksheet(idOrName: number | string): void {
    const sheet = this.getWorksheet(idOrName);
    if (sheet) this.#sheets.delete(sheet.id);
  }

  eachSheet(visit: (sheet: Worksheet, id: number) => void): void {
    for (const sheet of this.worksheets) visit(sheet, sheet.id);
  }

  getWorksheet(idOrName?: number | string): Worksheet | undefined {
    if (typeof idOrName === 'number') return this.#sheets.get(idOrName);
    if (typeof idOrName === 'string')
      return this.worksheets.find((sheet) => sheet.name === idOrName);
    let first: Worksheet | undefined;
    for (const sheet of this.#sheets.values()) {
      if (!first || sheet.id < first.id) first = sheet;
    }
    return first;
  }

  readonly xlsx = {
    writeBuffer: async (): Promise<Uint8Array> =>
      writeXlsx(this.worksheets, this.properties.date1904),
    writeFile: async (path: string): Promise<void> =>
      saveFile(path, writeXlsx(this.worksheets, this.properties.date1904)),
  };
}
