import { checkColumn, MAX_COLUMNS } from './address.js';
import type { Row } from './row.js';
import { Column } from './column.js';
import type { StyleValidation } from './field-editor.js';
import type { Worksheet } from './worksheet.js';

// Handles and explicit aliases belong to positions. A declaration travels
// with its column metadata. Stage both before any live coordinate changes.
export function prepareColumnSplice(
  sheet: Worksheet,
  current: readonly Column[],
  seenThrough: number,
  rows: Iterable<Row>,
  bindings: Map<string, number>,
  start: number,
  remove: number,
  insert: number,
  styles: StyleValidation,
) {
  const delta = insert - remove;
  const columns = current.slice();
  const first = start + insert;
  // Row edits can reach beyond the declared columns. Measure those positions
  // without allocating blank cells or publishing any part of the edit.
  let end = Math.max(current.length, seenThrough);
  for (const row of rows) {
    const width = row.allocatedWidth;
    end = Math.max(end, width, insert ? first - 1 : 0);
    if (width >= start + remove) end = Math.max(end, width + delta);
  }

  // Growth also moves the newly reached blank definitions. Shrinking reads
  // the blank source positions beyond the old end, leaving their handles in
  // place. Limit spare handles to the grid so a deletion at XFD is reversible.
  const last = Math.min(MAX_COLUMNS, end + Math.max(0, delta));
  const extent = Math.min(
    MAX_COLUMNS,
    Math.max(insert ? first - 1 : 0, last, delta < 0 && first <= last ? last - delta : 0),
  );
  if (delta > 0) {
    for (let i = MAX_COLUMNS - delta; i < current.length; i++) {
      const column = current[i]!;
      if (
        column.key !== undefined ||
        column.header !== undefined ||
        (column.width !== undefined && sheet.properties.defaultColWidth !== undefined) ||
        !column.isDefault
      )
        checkColumn(column.number + delta);
    }
  }
  while (columns.length < extent) columns.push(new Column(sheet, columns.length + 1));

  const keys = new Map(bindings);
  const changes: (() => void)[] = [];
  function move(to: number) {
    const target = columns[to - 1]!;
    const source = current[to - delta - 1];
    const previous = target.key;
    if (previous !== undefined && keys.get(previous) === to) keys.delete(previous);
    if (source?.key !== undefined) keys.set(source.key, to);
    changes.push(target.prepareShift(source, styles));
  }

  // Register a moved key before clearing its former slot. This preserves
  // its order and prevents a later move from deleting the new binding.
  if (delta > 0) for (let n = last; n >= first; n--) move(n);
  if (delta < 0) for (let n = first; n <= last; n++) move(n);

  return {
    columns,
    publish() {
      for (const apply of changes) apply();
      for (let n = start; n < first && n <= current.length; n++) columns[n - 1]!.defn = null;
      // Rows share this map, including rows created before the splice.
      bindings.clear();
      for (const [key, column] of keys) bindings.set(key, column);
    },
  };
}
