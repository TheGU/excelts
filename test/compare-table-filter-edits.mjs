#!/usr/bin/env node
// Usage: node test/compare-table-filter-edits.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { compareTableEdits } from './table-metadata-edits.mjs';

await compareTableEdits(
  [false, true].map((initial) => ({
    name: `filter button ${initial} to ${!initial}`,
    column: { filterButton: initial },
    edit(table) {
      table.getColumn(0).filterButton = !initial;
    },
    check(table, _reference, label) {
      assert.equal(table.getColumn(0).filterButton, !initial, label);
    },
  })),
);
