import { columnLabel, MAX_COLUMNS } from './address.js';
import type { CellMatrix, MatrixAddress } from './cell-matrix.js';
import type { Range } from './range.js';
import type { Worksheet } from './worksheet.js';

type Entry = { row: number; col: number; value: MatrixAddress };
const key = (row: number, col: number) => (row - 1) * MAX_COLUMNS + col;

// Ranges remain the membership index. Allocate metadata only for new points
// created while a template is assigned, including points inside merged runs.
export const templates = new WeakMap<CellMatrix, MatrixTemplate>();

export class MatrixTemplate {
  source: Record<string, unknown> | undefined;
  readonly #sheets = new WeakMap<Worksheet, Map<number, Entry>>();

  get(sheet: Worksheet, row: number, col: number) {
    return this.#sheets.get(sheet)?.get(key(row, col))?.value;
  }

  copy(): Record<string, unknown> | undefined {
    if (!this.source) return;
    // Match the reference's JSON copy, including its handling of dates.
    const value: unknown = JSON.parse(JSON.stringify(this.source));
    if (!value || typeof value !== 'object' || Array.isArray(value))
      throw new TypeError('Expected a matrix template record');
    return value as Record<string, unknown>;
  }

  prepare(sheet: Worksheet, row: number, col: number) {
    const value = this.copy();
    if (!value) return;
    const point: Entry = { row, col, value: value as MatrixAddress };
    // The caller owns custom fields. Only grid edits may move the coordinates.
    const property = (get: () => string | number) => ({
      get,
      enumerable: true,
      configurable: false,
    });
    Object.defineProperties(value, {
      sheetName: property(() => sheet.name),
      row: property(() => point.row),
      col: property(() => point.col),
      address: property(() => columnLabel(point.col) + point.row),
      $col$row: property(() => '$' + columnLabel(point.col) + '$' + point.row),
    });
    return () => {
      let points = this.#sheets.get(sheet);
      if (!points) {
        points = new Map();
        this.#sheets.set(sheet, points);
      }
      points.set(key(row, col), point);
    };
  }

  remove(sheet: Worksheet, range?: Range) {
    const points = this.#sheets.get(sheet);
    if (!points) return;
    if (!range) this.#sheets.delete(sheet);
    else if (range.count === 1) points.delete(key(range.top, range.left));
    else
      for (const [id, point] of points) if (range.contains(point.row, point.col)) points.delete(id);
  }

  splice(sheet: Worksheet, axis: 'row' | 'column', start: number, remove: number, insert: number) {
    const points = this.#sheets.get(sheet);
    if (!points) return;
    const field = axis === 'row' ? 'row' : 'col';
    const moved = new Map<number, Entry>();
    for (const point of points.values()) {
      if (point[field] >= start) {
        if (point[field] < start + remove) continue;
        point[field] += insert - remove;
      }
      moved.set(key(point.row, point.col), point);
    }
    this.#sheets.set(sheet, moved);
  }
}
