import { saveFile } from '#file';
import { Worksheet } from './core/worksheet.js';
import { writeXlsx } from './xlsx/write.js';

export class Workbook {
  readonly #sheets: Worksheet[] = [];

  get worksheets(): readonly Worksheet[] {
    return this.#sheets.slice();
  }

  addWorksheet(name = `sheet${this.#sheets.length + 1}`): Worksheet {
    const sheet = new Worksheet(this.#sheets.length + 1, name);
    if (this.#sheets.some((existing) => existing.name.toLowerCase() === name.toLowerCase())) {
      throw new Error(`Duplicate worksheet name: ${name}`);
    }
    this.#sheets.push(sheet);
    return sheet;
  }

  getWorksheet(idOrName: number | string = 1): Worksheet | undefined {
    return typeof idOrName === 'number'
      ? this.#sheets[idOrName - 1]
      : this.#sheets.find((sheet) => sheet.name === idOrName);
  }

  readonly xlsx = {
    writeBuffer: async (): Promise<Uint8Array> => writeXlsx(this.#sheets),
    writeFile: async (path: string): Promise<void> => saveFile(path, writeXlsx(this.#sheets)),
  };
}
