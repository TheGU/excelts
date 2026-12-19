// Type-check one unchanged set of consumer programs against each declaration entry.
// The programs use placeholder paths and are never executed.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { readdirSync } from 'node:fs';
const [prefix, compiler = prefix] = process.argv.slice(2);
if (!prefix) throw new Error('Pass the isolated ExcelJS and TypeScript prefixes');
const reference = createRequire(resolve(prefix, 'package.json'));
assert.equal(reference('exceljs/package.json').version, '4.4.0');
const ts = createRequire(resolve(compiler, 'package.json'))('typescript');
const files = readdirSync('test/consumers')
  .filter((n) => /\.[mc]ts$/.test(n))
  .map((n) => resolve('test/consumers', n));
assert.ok(files.length > 0);
for (const [name, entry] of [
  ['ExcelJS', reference.resolve('exceljs/index.d.ts')],
  ['ExcelTS', resolve('dist/index.d.ts')],
]) {
  const program = ts.createProgram(files, {
    target: ts.ScriptTarget.ES2022,
    module: ts.ModuleKind.NodeNext,
    strict: true,
    esModuleInterop: true,
    skipLibCheck: false,
    noEmit: true,
    paths: { exceljs: [entry] },
    types: ['node'],
  });
  const errors = ts.getPreEmitDiagnostics(program);
  if (errors.length) {
    console.error(
      ts.formatDiagnostics(errors, {
        getCurrentDirectory: process.cwd,
        getCanonicalFileName: (name) => name,
        getNewLine: () => '\n',
      }),
    );
    throw new Error(name + ' consumer type errors: ' + errors.length);
  }
  console.log(
    name + ' compiled ' + files.length + ' migration fixtures with TypeScript ' + ts.version,
  );
}
