import { defaultValueName, isPivotFunction, rangeSource } from '../../core/pivot-table.js';
import type { PivotSummary } from '../../core/preserved.js';
import { Range } from '../../core/range.js';
import { builtinFormatCode } from '../number-formats.js';
import { invalid } from './budget.js';
import type { PivotRecord } from './kept-rules.js';

// The names of the file that differ from ours.
const functions: Readonly<Record<string, string>> = {
  countNums: 'countNumbers',
  stdDevp: 'stdDevP',
  varp: 'varP',
};

/** What a loaded pivot table shows. Fields that it does not name well are left out. */
export function pivotSummary(
  table: PivotRecord,
  cache: PivotRecord,
  numberFormats: ReadonlyMap<number, string>,
): PivotSummary {
  const fields = (numbers: readonly string[]) =>
    numbers.flatMap((x) => (/^\d+$/.test(x) ? (cache.fields[Number(x)] ?? []) : []));
  const { ref, sheet, name: tableName } = cache.source ?? {};
  const source =
    ref && sheet
      ? rangeSource(sheet, Range.parseCorners(ref))
      : tableName
        ? { table: tableName }
        : undefined;
  return {
    name: table.name || invalid('PACKAGE'),
    area: Range.parseCorners(table.location ?? invalid('PACKAGE')).range,
    ...(source !== undefined && { source }),
    rows: fields(table.rows),
    columns: fields(table.columns),
    filters: fields(table.filters),
    values: table.values.flatMap(({ fld, subtotal = 'sum', name, numFmtId }) => {
      const [field] = fields([fld ?? '']);
      const summary = functions[subtotal] ?? subtotal;
      if (field === undefined || !isPivotFunction(summary)) return [];
      const id = Number(numFmtId || 0);
      const numFmt = id ? (numberFormats.get(id) ?? builtinFormatCode(id)) : undefined;
      return {
        field,
        function: summary,
        name: name || defaultValueName(summary, field),
        ...(numFmt !== undefined && { numFmt }),
      };
    }),
  };
}
