// Runs ExcelJS 4.4.0's own specs against the built ExcelTS package.
// Usage: node test/upstream-specs.mjs <exceljs v4.4.0 checkout> <prefix with spec dependencies> [--reference]
// Run after npm run build. --reference runs the same specs against ExcelJS itself as a control.
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const referenceOnly = process.argv.includes('--reference');
const [checkoutArg, prefixArg] = process.argv.slice(2).filter((arg) => arg !== '--reference');
if (!checkoutArg || !prefixArg)
  throw new Error('Pass the ExcelJS checkout and the spec dependency prefix');
const checkout = path.resolve(checkoutArg);
const prefix = path.resolve(prefixArg);
const version = JSON.parse(fs.readFileSync(path.join(checkout, 'package.json'), 'utf8')).version;
if (version !== '4.4.0') throw new Error(`Expected ExcelJS 4.4.0 in ${checkout}, found ${version}`);
const built = path.join(root, 'lib', 'index.js');
if (!referenceOnly && !fs.existsSync(built))
  throw new Error('Run npm run build before the upstream specs');

const timeoutMs = 170_000;
// Totals when run on ExcelJS itself. A failing hook or a stray rejection can cut a
// run short, so a lower count fails even if every spec that ran has passed.
const groups = [
  { name: 'integration', dir: 'spec/integration', requires: ['spec/config/setup'], total: 193 },
  { name: 'end-to-end', dir: 'spec/end-to-end', requires: ['spec/config/setup'], total: 1 },
  {
    name: 'unit/doc',
    dir: 'spec/unit/doc',
    requires: ['spec/config/setup', 'spec/config/setup-unit'],
    total: 136,
  },
];

// Known differences, keyed by full title. An entry whose spec passes is stale and fails the run.
const expected = referenceOnly
  ? new Map()
  : new Map([
      [
        'github issues issue 234 - Broken XLSX because of "vertical tab" ascii character in a cell',
        "control characters are kept with Excel's escape",
      ],
      [
        'WorkbookReader with a spreadsheet that is missing some files in the zip container should not break',
        'input without a workbook part is rejected',
      ],
      [
        'Worksheet When passed a non-Excel file Should not break when importing a .numbers file',
        'input without a workbook part is rejected',
      ],
      [
        'WorkbookReader with a spreadsheet that has an XML parse error in a worksheet should reject the promise with the sax error',
        'parse errors are reported without the sax text',
      ],
      ['Worksheet Values Splice Rows Remove defined names', 'invalid defined names are rejected'],
      ['Worksheet Values Splice Rows Insert defined names', 'invalid defined names are rejected'],
      ['Worksheet Values Splice Rows Replace defined names', 'invalid defined names are rejected'],
      [
        'Worksheet Values Splice Columns Remove defined names',
        'invalid defined names are rejected',
      ],
      [
        'Worksheet Values Splice Columns Insert defined names',
        'invalid defined names are rejected',
      ],
      [
        'Worksheet Values Splice Columns Replace defined names',
        'invalid defined names are rejected',
      ],
      [
        'WorkbookReader Serialise xlsx file',
        'options passed to read() add to the documented defaults, so shared text is resolved',
      ],
      [
        'WorkbookReader with a spreadsheet that contains images with image`s tl anchor Should anchor width equals to column width when custom',
        'picture positions follow the real size of the cell',
      ],
      [
        'WorkbookReader with a spreadsheet that contains images with image`s br anchor Should anchor width equals to column width when custom',
        'picture positions follow the real size of the cell',
      ],
      [
        'WorkbookReader with a spreadsheet that contains images with image`s tl anchor Should anchor height equals to row height',
        'picture positions follow the real size of the cell',
      ],
      [
        'WorkbookReader with a spreadsheet that contains images with image`s br anchor Should anchor height equals to row height',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor colWidth should colWidth equals 640000 when worksheet is undefined',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor colWidth should colWidth equals 640000 when column has not set custom width',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor colWidth should colWidth equals column width',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor rowHeight should rowHeight equals 180000 when worksheet is undefined',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor rowHeight should rowHeight equals 180000 when row has not set height',
        'picture positions follow the real size of the cell',
      ],
      [
        'Anchor rowHeight should rowHeight equals row height',
        'picture positions follow the real size of the cell',
      ],
      [
        'Workbook Images stores embedded image with hyperlinks',
        'a sized picture with editAs "absolute" is stored between two corners, as Excel requires',
      ],
      [
        'Worksheet Merge Cells preserves merges after row inserts',
        'the spec walks the private row._cells array',
      ],
    ]);

// The format requires eight-digit colors and has no "error" alert style. ExcelTS
// writes valid equivalents. Correct both in the copied fixtures so the specs
// still check everything else.
function correctFixtures(dir) {
  for (const entry of fs.readdirSync(dir, { recursive: true, withFileTypes: true })) {
    if (!entry.isFile() || !/\.js(?:on)?$/.test(entry.name)) continue;
    const file = path.join(entry.parentPath, entry.name);
    const text = fs.readFileSync(file, 'utf8');
    const next = text
      .replace(/(argb["']?\s*:\s*["'])(?=[0-9a-f]{6}["'])/gi, '$1FF')
      .replace(/(errorStyle["']?\s*:\s*["'])error(?=["'])/g, '$1stop');
    if (next !== text) fs.writeFileSync(file, next);
  }
}

// Replaces the copied spec/utils/verquire.js so specs load the built ExcelTS package.
function adapter() {
  return `'use strict';
const excelts = require(${JSON.stringify(built)});
const main = excelts.default || excelts;
module.exports = function verquire(name) {
  if (name === 'exceljs') return main;
  if (name === 'doc/enums') return excelts;
  if (name === 'doc/anchor') return excelts.Anchor;
  return require('../../lib/' + name);
};
`;
}

function run(cmd, args, cwd) {
  return new Promise((resolve) => {
    const child = spawn(cmd, args, { cwd, timeout: timeoutMs, stdio: ['ignore', 'pipe', 'pipe'] });
    let stdout = '';
    let stderr = '';
    child.stdout.on('data', (data) => (stdout += data));
    child.stderr.on('data', (data) => (stderr += data));
    child.on('close', (code, signal) => resolve({ stdout, stderr, status: code ?? signal }));
  });
}

// Mocha's JSON reporter prints one object; anything before or after it is spec output.
function parseReport(stdout) {
  const start = stdout.search(/^\{\n\s+"stats"/m);
  const end = stdout.lastIndexOf('\n}');
  if (start < 0 || end < start) return null;
  try {
    return JSON.parse(stdout.slice(start, end + 2));
  } catch {
    return null;
  }
}

async function runGroup(group) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), `excelts-${group.name.replace('/', '-')}-`));
  try {
    for (const name of ['spec', 'lib', 'test', 'package.json', 'excel.js']) {
      fs.cpSync(path.join(checkout, name), path.join(dir, name), { recursive: true });
    }
    fs.symlinkSync(path.join(prefix, 'node_modules'), path.join(dir, 'node_modules'), 'dir');
    correctFixtures(path.join(dir, 'spec'));
    if (!referenceOnly) fs.writeFileSync(path.join(dir, 'spec', 'utils', 'verquire.js'), adapter());
    const mocha = path.join(prefix, 'node_modules', 'mocha', 'bin', 'mocha');
    const args = [
      mocha,
      '--exit',
      '--reporter',
      'json',
      ...group.requires.flatMap((file) => ['--require', file]),
      group.dir,
      '--recursive',
    ];
    const { stdout, stderr, status } = await run(process.execPath, args, dir);
    const report = parseReport(stdout);
    if (!report) throw new Error(`no JSON report (${status}): ${stderr.slice(-300).trim()}`);
    return report;
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

const results = await Promise.all(
  groups.map((group) =>
    runGroup(group).then(
      (report) => ({ group, report }),
      (error) => ({ group, error }),
    ),
  ),
);

const firstLine = (failure) =>
  (failure.err?.message ?? '(no message)').split('\n')[0].slice(0, 160);
const allPasses = new Set(
  results.flatMap(({ report }) => report?.passes.map((t) => t.fullTitle) ?? []),
);
const unexpected = new Map();
const stale = [];
const matchedTitles = new Set();
let broken = false;

for (const { group, report, error } of results) {
  if (error) {
    broken = true;
    console.log(`${group.name}: ${error.message}`);
    continue;
  }
  const { stats } = report;
  const short = stats.tests < group.total;
  broken ||= short;
  console.log(
    `${group.name}: ${short ? 'INCOMPLETE, ' : ''}${stats.tests} tests, ${stats.passes} passed, ${stats.failures} failed (ExcelJS total ${group.total})`,
  );
  for (const failure of report.failures) {
    if (expected.has(failure.fullTitle)) {
      matchedTitles.add(failure.fullTitle);
      continue;
    }
    const key = firstLine(failure);
    if (!unexpected.has(key)) unexpected.set(key, []);
    unexpected.get(key).push(failure.fullTitle);
  }
}

for (const title of expected.keys()) {
  if (allPasses.has(title)) stale.push(title);
}
const notRun = [...expected.keys()].filter(
  (title) => !matchedTitles.has(title) && !allPasses.has(title),
);

const count = [...unexpected.values()].reduce((sum, titles) => sum + titles.length, 0);
console.log(`\nexpected failures seen: ${matchedTitles.size} of ${expected.size}`);
if (notRun.length) console.log(`expected but not run this time: ${notRun.length}`);
if (count) {
  console.log(`\nunexpected failures: ${count}`);
  const ordered = [...unexpected.entries()].sort((a, b) => b[1].length - a[1].length);
  for (const [message, titles] of ordered) {
    console.log(`\n[${titles.length}] ${message}`);
    for (const title of titles) console.log(`  - ${title.slice(0, 200)}`);
  }
}
if (stale.length) {
  console.log('\nstale entries (now pass; remove from expected):');
  for (const title of stale) console.log(`  - ${title}`);
}
const failed = broken || count > 0 || stale.length > 0;
console.log(`\n${failed ? 'FAILED' : 'OK'}`);
process.exitCode = failed ? 1 : 0;
