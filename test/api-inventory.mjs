// Isolated reference installation keeps ExcelJS and the compiler API outside our dependency tree.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { resolve } from 'node:path';
import { readFileSync } from 'node:fs';

const [referencePrefix, compilerPrefix = referencePrefix] = process.argv.slice(2);
if (!referencePrefix)
  throw new Error('Usage: node test/api-inventory.mjs <reference prefix> [compiler prefix]');
const ref = createRequire(resolve(referencePrefix, 'package.json'));
assert.equal(ref('exceljs/package.json').version, '4.4.0');
const ts = createRequire(resolve(compilerPrefix, 'package.json'))('typescript');
const input = ref.resolve('exceljs/index.d.ts');
const output = resolve('dist/index.d.ts');
const program = ts.createProgram([input, output], {
  target: ts.ScriptTarget.ES2022,
  module: ts.ModuleKind.NodeNext,
  skipLibCheck: true,
});
const checker = program.getTypeChecker();

function inspect(file) {
  const api = new Map();
  function visit(symbol, prefix) {
    for (const item of checker.getExportsOfModule(symbol)) {
      const name = prefix + item.name;
      const target = item.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(item) : item;
      if (
        target.flags & ts.SymbolFlags.NamespaceModule ||
        target.flags & ts.SymbolFlags.ValueModule
      ) {
        api.set(name, []);
        visit(target, name + '.');
      } else if (
        target.flags &
        (ts.SymbolFlags.Interface | ts.SymbolFlags.Class | ts.SymbolFlags.TypeAlias)
      ) {
        const type = checker.getDeclaredTypeOfSymbol(target);
        api.set(
          name,
          checker
            .getPropertiesOfType(type)
            .filter(
              (prop) =>
                !prop.declarations?.some(
                  (node) =>
                    ts.getCombinedModifierFlags(node) &
                    (ts.ModifierFlags.Private | ts.ModifierFlags.Protected),
                ),
            )
            .map((prop) => prop.name)
            .filter((n) => !n.startsWith('__@')),
        );
      } else if (target.flags & ts.SymbolFlags.Enum) {
        api.set(
          name,
          checker.getExportsOfModule(target).map((member) => member.name),
        );
      } else api.set(name, []);
    }
  }
  const source = program.getSourceFile(file);
  assert.ok(source, 'Build ExcelTS first');
  visit(checker.getSymbolAtLocation(source), '');
  return api;
}
const upstream = inspect(input),
  current = inspect(output);
assert.ok(
  upstream.get('Worksheet')?.includes('getCell') &&
    upstream.get('Buffer')?.includes('byteLength') &&
    upstream.get('RowValues')?.includes('push') &&
    current.get('Workbook')?.includes('addWorksheet'),
);
const absent = [],
  partial = [];
for (const [name, members] of upstream) {
  if (!current.has(name)) absent.push(name);
  else {
    const missing = members.filter((key) => !current.get(name).includes(key));
    if (missing.length) partial.push([name, missing]);
  }
}
const lines = [
  '# Public declaration gaps',
  '',
  'Generated from ExcelJS 4.4.0 and the built ExcelTS declarations. This report compares exported names and public member names, including inherited interface members and properties common to type alias alternatives. Overloads, parameter types, enum values, type assignability, runtime exports and behavior require separate checks. An absent type may have a partial inline equivalent. See [workflow coverage](FEATURES.md).',
  '',
  `Of ${upstream.size} upstream exported names including nested namespaces, ${absent.length} are absent by name. The scan found missing members in ${partial.length} matching declarations.`,
  '',
  '## Missing exported names',
  '',
  ...(absent.length ? [] : ['No missing exported names detected.']),
  ...absent.sort().map((name) => `- \`${name}\``),
  '',
  '## Missing members of matching declarations',
  '',
  ...(partial.length ? [] : ['No missing member names detected.']),
  ...partial
    .sort(([a], [b]) => a.localeCompare(b))
    .map(
      ([name, names]) =>
        `- **${name}** — ${names
          .sort()
          .map((n) => '\`' + n + '\`')
          .join(', ')}`,
    ),
  '',
  '## Reproduce',
  '',
  'Install ExcelJS 4.4.0 and TypeScript 5.9.3 in a separate npm prefix. Build ExcelTS and run `node test/api-inventory.mjs "$prefix"`. Pass a second prefix for TypeScript if the tools are installed separately. TypeScript 5 supplies the compiler API for this isolated check. The project build uses the compiler pinned in package.json.',
  '',
];
const report = lines.join('\n');
if (process.env.CHECK_INVENTORY) assert.equal(report, readFileSync('docs/API-GAPS.md', 'utf8'));
else process.stdout.write(report);
