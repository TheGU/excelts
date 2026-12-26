import { columnLabel, MAX_COLUMNS } from './address.js';
import type { CellMatrix, MatrixAddress } from './cell-matrix.js';
import type { Range } from './range.js';
import { subtract } from './regions.js';
import { spliceRange } from './splice.js';
import type { Worksheet } from './worksheet.js';

type Region = { range: Range; snapshot: Record<string, unknown> };
type Entry = { row: number; col: number; value: MatrixAddress };
const key = (row: number, col: number) => (row - 1) * MAX_COLUMNS + col;

// Ranges own membership. Template snapshots cover only newly named areas,
// and a point gets an independent mutable copy on first access.
export const templates = new WeakMap<CellMatrix, MatrixTemplate>();

export class MatrixTemplate {
  source: Record<string, unknown> | undefined;
  readonly #sheets = new WeakMap<Worksheet, Map<number, Entry>>();

  readonly #regions = new WeakMap<Worksheet, Region[]>();

  get(sheet: Worksheet, row: number, col: number) {
    const cached = this.#sheets.get(sheet)?.get(key(row, col));
    if (cached) return cached.value;
    const region = this.#regions.get(sheet)?.find(({ range }) => range.contains(row, col));
    if (!region) return undefined;
    return this.#install(sheet, row, col, structuredClone(region.snapshot));
  }

  addRanges(sheet: Worksheet, ranges: readonly Range[]) {
    const snapshot = this.copy();
    if (!snapshot) return;
    const regions = this.#regions.get(sheet) ?? [];
    for (const range of ranges) regions.push({ range, snapshot });
    this.#regions.set(sheet, regions);
  }

  #transform(sheet: Worksheet, edit: (range: Range) => Range[]) {
    const regions = this.#regions.get(sheet);
    if (!regions) return;
    const next = regions.flatMap(({ range, snapshot }) =>
      edit(range).map((part) => ({ range: part, snapshot })),
    );
    if (next.length) this.#regions.set(sheet, next);
    else this.#regions.delete(sheet);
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
    return () => this.#install(sheet, row, col, value);
  }

  #install(sheet: Worksheet, row: number, col: number, value: Record<string, unknown>) {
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
    let points = this.#sheets.get(sheet);
    if (!points) {
      points = new Map();
      this.#sheets.set(sheet, points);
    }
    points.set(key(row, col), point);
    return point.value;
  }

  remove(sheet: Worksheet, range?: Range) {
    if (!range) {
      this.#sheets.delete(sheet);
      this.#regions.delete(sheet);
      return;
    }
    this.#transform(sheet, (source) => subtract(source, range));
    const points = this.#sheets.get(sheet);
    if (!points) return;
    if (range.count === 1) points.delete(key(range.top, range.left));
    else
      for (const [id, point] of points) if (range.contains(point.row, point.col)) points.delete(id);
  }

  splice(
    sheet: Worksheet,
    axis: 'row' | 'column',
    start: number,
    remove: number,
    insert: number,
    onlyRow?: number,
    edit = (range: Range) => spliceRange(range, axis, start, remove, insert, onlyRow),
  ) {
    this.#transform(sheet, edit);
    const points = this.#sheets.get(sheet);
    if (!points) return;
    const field = axis === 'row' ? 'row' : 'col';
    const moved = new Map<number, Entry>();
    for (const point of points.values()) {
      if ((onlyRow === undefined || point.row === onlyRow) && point[field] >= start) {
        if (point[field] < start + remove) continue;
        point[field] += insert - remove;
      }
      moved.set(key(point.row, point.col), point);
    }
    this.#sheets.set(sheet, moved);
  }
}
