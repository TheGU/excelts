#!/usr/bin/env node
// Usage: node test/compare-table-display-name.mjs /tmp/excelts-reference [--reference]
import assert from 'node:assert/strict';
import { strFromU8, unzipSync } from 'fflate';
import { compareTableEdits } from './table-metadata-edits.mjs';

await compareTableEdits([
  {
    name: 'display name',
    edit(table) {
      table.displayNamename = 'NewLabel';
    },
    check(table, reference, label) {
      // The ExcelJS getter reads displyName, even though its setter and XML use displayName.
      assert.equal(table.table.displayName, 'NewLabel', label);
      assert.equal(table.displayName, reference ? 'Stock' : 'NewLabel', label);
    },
    checkXml(bytes, label) {
      const xml = strFromU8(unzipSync(new Uint8Array(bytes))['xl/tables/table1.xml']);
      assert.match(xml, /\bdisplayName="NewLabel"/, label);
    },
  },
]);
