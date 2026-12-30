// Isolated reference installation keeps ExcelJS and the compiler API outside our dependency tree.
import assert from 'node:assert/strict';
import { format } from 'prettier';
import { scalarReads, nullReads, presentReads } from './scalar-reads.mjs';
import { samples } from './runtime-samples.mjs';
import ExcelTS from '@thegu/excelts';
import { primitiveCalls } from './primitive-calls.mjs';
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
const output = resolve('lib/index.d.ts');
const program = ts.createProgram([input, output], {
  target: ts.ScriptTarget.ES2022,
  module: ts.ModuleKind.NodeNext,
  skipLibCheck: true,
  strictNullChecks: true,
});
const checker = program.getTypeChecker();

// Merge overlapping arities so an optional parameter and two overloads
// accepting the same argument counts compare equally.
function acceptedCounts(signatures) {
  const spans = signatures.map((signature) => {
    const rest = signature.parameters.at(-1)?.valueDeclaration?.dotDotDotToken;
    return [signature.minArgumentCount, rest ? Infinity : signature.parameters.length];
  });
  const merged = [];
  for (const [min, max] of spans.sort(([a], [b]) => a - b)) {
    const last = merged.at(-1);
    if (last && min <= last[1] + 1) last[1] = Math.max(last[1], max);
    else merged.push([min, max]);
  }
  return merged;
}

function describe(spans) {
  if (!spans.length) return 'property';
  return spans
    .map(([min, max]) =>
      min === max ? String(min) : max === Infinity ? min + '+' : min + '–' + max,
    )
    .join(', ');
}

function inspect(file) {
  const api = new Map(),
    calls = new Map(),
    special = new Map(),
    enums = new Map(),
    aliases = new Map(),
    properties = new Map(),
    declared = new Set();
  function visit(symbol, prefix) {
    for (const item of checker.getExportsOfModule(symbol)) {
      const name = prefix + item.name;
      const target = item.flags & ts.SymbolFlags.Alias ? checker.getAliasedSymbol(item) : item;
      if (target.flags & (ts.SymbolFlags.Class | ts.SymbolFlags.Function)) {
        const value = checker.getTypeOfSymbolAtLocation(target, target.valueDeclaration ?? source);
        if (target.flags & ts.SymbolFlags.Class)
          special.set('new ' + name, acceptedCounts(value.getConstructSignatures()));
        else special.set(name, acceptedCounts(value.getCallSignatures()));
      }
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
        if (target.flags & ts.SymbolFlags.TypeAlias) aliases.set(name, type);
        const publicMembers = checker
          .getPropertiesOfType(checker.getNonNullableType(type))
          .filter(
            (prop) =>
              !prop.declarations?.some(
                (node) =>
                  ts.getCombinedModifierFlags(node) &
                  (ts.ModifierFlags.Private | ts.ModifierFlags.Protected),
              ),
          );
        const members = publicMembers.filter((prop) => !prop.name.startsWith('__@'));
        const iterator = publicMembers.find((prop) =>
          prop.declarations?.some(
            (node) =>
              node.name &&
              ts.isComputedPropertyName(node.name) &&
              node.name.expression.getText() === 'Symbol.asyncIterator',
          ),
        );
        if (iterator) {
          const value = checker.getTypeOfSymbolAtLocation(
            iterator,
            iterator.valueDeclaration ?? source,
          );
          special.set(name + '[Symbol.asyncIterator]', acceptedCounts(value.getCallSignatures()));
        }
        api.set(
          name,
          members.map((prop) => prop.name),
        );
        for (const prop of members) {
          const value = checker.getTypeOfSymbolAtLocation(prop, prop.valueDeclaration ?? source);
          const member = name + '.' + prop.name;
          properties.set(member, value);
          // Exclude inherited built-ins such as string.length and Array.map
          // while retaining fields contributed by other ExcelJS declarations.
          if (prop.declarations?.some((node) => node.getSourceFile() === source))
            declared.add(member);
          calls.set(member, acceptedCounts(checker.getNonNullableType(value).getCallSignatures()));
        }
      } else if (target.flags & ts.SymbolFlags.Enum) {
        const constants = new Map();
        for (const item of checker.getExportsOfModule(target)) {
          const declaration = item.valueDeclaration;
          if (declaration && ts.isEnumMember(declaration))
            constants.set(item.name, checker.getConstantValue(declaration));
        }
        enums.set(name, constants);
        api.set(name, [...constants.keys()]);
      } else api.set(name, []);
    }
  }
  const source = program.getSourceFile(file);
  assert.ok(source, 'Build ExcelTS first');
  visit(checker.getSymbolAtLocation(source), '');
  return { api, calls, enums, aliases, properties, special, declared };
}
const reference = inspect(input),
  candidate = inspect(output);
const { api: upstream, calls: expectedCalls } = reference;
const { api: current, calls: actualCalls } = candidate;

// Inspect descriptors only. A getter may allocate a row, consume a stream
// or throw outside its normal lifecycle. Never call it just to classify it.
function runtimeKind(instance, key) {
  for (
    let object = instance;
    object && object !== Object.prototype;
    object = Object.getPrototypeOf(object)
  ) {
    const descriptor = Object.getOwnPropertyDescriptor(object, key);
    if (!descriptor) continue;
    if (!('value' in descriptor)) return 'accessor';
    return typeof descriptor.value === 'function' ? 'method' : 'data';
  }
  return 'absent';
}

async function compareMethods() {
  const upstreamObjects = await samples(ref('exceljs'));
  const candidates = await samples(ExcelTS);
  const rows = [],
    differences = [];
  for (const [object, instance] of Object.entries(upstreamObjects)) {
    const declaration =
      object === 'WorksheetWriter'
        ? 'Worksheet'
        : ['WorkbookWriter', 'WorkbookReader', 'WorksheetReader'].includes(object)
          ? 'stream.xlsx.' + object
          : object;
    const names = upstream.get(declaration);
    if (!names) continue;
    let scanned = 0,
      sourceMethods = 0,
      candidateMethods = 0;
    for (const key of names) {
      const member = declaration + '.' + key;
      if (!expectedCalls.get(member)?.length) continue;
      scanned++;
      const source = runtimeKind(instance, key);
      const target = runtimeKind(candidates[object], key);
      if (source === 'method') sourceMethods++;
      if (target === 'method') candidateMethods++;
      if (source !== 'method' || target !== 'method')
        differences.push({ object, key, source, target });
    }
    if (scanned) rows.push({ object, scanned, sourceMethods, candidateMethods });
  }
  assert.ok(
    differences.some(
      (item) =>
        item.object === 'WorkbookReader' && item.key === 'getImage' && item.source === 'absent',
    ),
  );
  for (const key of ['columns', 'dimensions'])
    assert.ok(
      differences.some(
        (item) =>
          item.object === 'WorksheetReader' && item.key === key && item.source === 'accessor',
      ),
    );
  const count = (field) => rows.reduce((n, row) => n + row[field], 0);
  const total = {
    object: 'Total',
    scanned: count('scanned'),
    sourceMethods: count('sourceMethods'),
    candidateMethods: count('candidateMethods'),
  };
  const missing = differences.filter(
    (item) => item.source === 'method' && item.target !== 'method',
  ).length;
  return { rows, differences, total, missing };
}
const methodCheck = await compareMethods();

function literalValues(type) {
  const defined = checker.getNonNullableType(type);
  const values = defined.isUnion() ? defined.types : [defined];
  if (!values.every((t) => t.isStringLiteral() && !(t.flags & ts.TypeFlags.EnumLiteral))) return;
  return values.map((t) => t.value).sort();
}
function valueDifferences(expected, actual) {
  const results = [];
  for (const [name, type] of expected) {
    const values = literalValues(type);
    if (!values) continue;
    const other = actual.get(name);
    const missing = values.filter(
      (value) => !other || !checker.isTypeAssignableTo(checker.getStringLiteralType(value), other),
    );
    const accepted = other && literalValues(other);
    const extra = accepted?.filter((value) => !values.includes(value));
    results.push({ name, values, missing, extra, other: other && checker.typeToString(other) });
  }
  return results;
}
const aliasChecks = valueDifferences(reference.aliases, candidate.aliases);
const propertyChecks = valueDifferences(reference.properties, candidate.properties);
const literals = [...aliasChecks, ...propertyChecks];
const literalDifferences = [];
for (const { name, missing, extra, other } of literals) {
  const label = '- `' + name + '` ';
  if (missing.length) literalDifferences.push(label + 'is missing ' + missing.join(', ') + '.');
  if (extra?.length) literalDifferences.push(label + 'also accepts ' + extra.join(', ') + '.');
  if (!extra && other)
    literalDifferences.push(label + 'uses `' + other + '` instead of a finite literal type.');
}
const enumGaps = [];
let constantCount = 0;
for (const [name, constants] of reference.enums) {
  for (const [key, value] of constants) {
    assert.notEqual(value, undefined);
    constantCount++;
    const actual = candidate.enums.get(name)?.get(key);
    if (actual !== value) enumGaps.push([name + '.' + key, value, actual]);
  }
}
assert.equal(reference.enums.size, 7);
assert.equal(reference.enums.get('PaperSize').get('A4'), 9);
assert.equal(reference.enums.get('ErrorValue').get('Ref'), '#REF!');
assert.equal(aliasChecks.find((row) => row.name === 'IconSetTypes').values.length, 21);
assert.equal(propertyChecks.find((row) => row.name === 'FillPattern.pattern').values.length, 19);
assert.equal(
  propertyChecks.find((row) => row.name === 'TableStyleProperties.theme').values.length,
  60,
);
function covers(expected, actual) {
  return expected.every(([min, max]) => actual.some(([lo, hi]) => lo <= min && hi >= max));
}
const specialChecks = [...reference.special].map(([name, expected]) => {
  const actual = candidate.special.get(name) ?? [];
  return {
    name,
    expected: describe(expected),
    actual: actual.length ? describe(actual) : 'absent',
    matches: covers(expected, actual),
  };
});
assert.equal(reference.special.size, 8);
assert.equal(describe(reference.special.get('new Anchor')), '0–1');
assert.equal(
  describe(reference.special.get('stream.xlsx.WorkbookReader[Symbol.asyncIterator]')),
  '0',
);
const callGaps = [];
let scanned = 0;
for (const [name, expected] of expectedCalls) {
  if (!expected.length) continue;
  scanned++;
  const actual = actualCalls.get(name);
  if (!actual) continue; // Already listed under missing names.
  if (!covers(expected, actual)) {
    callGaps.push([name, describe(expected), describe(actual)]);
  }
}
assert.equal(describe(expectedCalls.get('stream.xlsx.WorksheetReader.columns')), '0');
assert.equal(describe(expectedCalls.get('Worksheet.fillFormula')), '2–3');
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
const probes = primitiveCalls(ts, program, reference.properties, input, output, reference.declared);
const signatures = probes.signatures;
const totals = { owner: 'Total', signatures: 0, tested: 0, calls: 0, failures: 0 };
for (const row of signatures.rows)
  for (const field of ['signatures', 'tested', 'calls', 'failures']) totals[field] += row[field];
assert.equal(totals.signatures, totals.tested + signatures.excluded.length);
assert.equal(totals.failures, signatures.gaps.length);
const coveredReads = Object.entries(scalarReads).flatMap(([owner, keys]) =>
  keys.map((key) => owner + '.' + key),
);
assert.deepEqual(
  coveredReads.sort(),
  probes.readGaps.map((label) => label.split(' → ')[0]).sort(),
  'Update the paired scalar read probe for changed assignment gaps',
);
const fields = probes.fields;
const records = new Map();
for (const field of fields) {
  if (!records.has(field.owner)) records.set(field.owner, []);
  records.get(field.owner).push(field);
}
const recordWrites = fields.filter((field) => !field.readonly);
assert.equal(fields.length, 320, 'Review the ExcelJS 4.4.0 scalar record inventory');
assert.equal(recordWrites.length, 319, 'Review writable ExcelJS record members');
const badReads = fields.filter((field) => field.readError);
const badWrites = recordWrites.filter((field) => field.writeError);
assert.equal(probes.readVariants.count, probes.readCount + fields.length);
assert.equal(probes.readVariants.owners.length, probes.readGaps.length);
assert.equal(probes.readVariants.records.length, badReads.length);
const label = (value) => '`' + value + '`';
const affected = (group, key) =>
  group
    .filter((field) => field[key])
    .map(
      (field) =>
        label(field.method) +
        (key === 'writeError' && field[key] !== 2540 ? ' (TS' + field[key] + ')' : ''),
    )
    .sort()
    .join(', ');
assert.ok(records.get('DataValidation')?.some((field) => field.method === 'operator'));
assert.ok(records.get('Font')?.some((field) => field.method === 'bold'));
assert.ok(!records.has('Workbook') && !records.has('TableColumn'));
assert.ok(!records.get('Buffer')?.some((field) => field.method === 'byteLength'));

const { readVariants } = probes;
function readSummary(group, name) {
  const count = (reason) => group.filter((field) => field.reason === reason).length;
  return (
    '- ' +
    name +
    ' have ' +
    count('undefined') +
    ' reads that pass with undefined, ' +
    count('null') +
    ' that also need null and ' +
    count('present') +
    ' that still fail with both.'
  );
}
const differences = [...readVariants.owners, ...readVariants.records];
const otherReads = differences.filter((field) => field.reason !== 'undefined');
for (const [reason, members] of [
  ['null', nullReads],
  ['present', presentReads],
]) {
  assert.deepEqual(
    differences
      .filter((field) => field.reason === reason)
      .map((field) => field.member)
      .sort(),
    [...members].sort(),
    'Review the paired read cases in test/compare-record-reads.mjs',
  );
}
function describeRead({ member, expected, reason }) {
  const type = candidate.properties.get(member);
  assert.ok(type, member);
  // Show the literal choices even when a rule union is built from private aliases.
  const actual =
    type.isUnion() && type.types.every((part) => part.isStringLiteral())
      ? type.types.map((part) => checker.typeToString(part)).join(' | ')
      : checker.typeToString(type, undefined, ts.TypeFormatFlags.NoTruncation);
  return (
    '- ' +
    label(member) +
    ' expects ' +
    (member === 'TableStyleProperties.theme'
      ? 'a built-in table theme or undefined'
      : label(expected)) +
    ' in ExcelJS. ExcelTS exposes ' +
    label(actual) +
    (reason === 'null' ? '. Allowing null resolves this assignment.' : '.')
  );
}

const lines = [
  '# Public declaration gaps',
  '',
  'Generated from ExcelJS 4.4.0 and the built ExcelTS declarations. This report compares exported names and public member names, including inherited interface members and properties common to type alias alternatives. The callable member section checks argument counts across overloads. The value checks compare enum constants and finite string literals. Full signature assignability, runtime exports and behavior require separate checks. An absent type may have a partial inline equivalent. See [workflow coverage](FEATURES.md).',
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
  '## Declaration values',
  '',
  `Checked ${constantCount} constants in ${reference.enums.size} enums. Found ${enumGaps.length} missing or changed values. This includes the ExcelJS const enum \`PaperSize\`. The [runtime comparison](../test/compare.mjs) checks the six enum objects present in the Node package separately.`,
  '',
  ...enumGaps.map(
    ([name, expected, actual]) =>
      '- \`' + name + '\` expects \`' + expected + '\` and found \`' + actual + '\`.',
  ),
  ...(enumGaps.length ? [''] : []),
  `Checked ${aliasChecks.length} exported aliases and ${propertyChecks.length} properties whose non-null types consist entirely of string literals. Found ${literals.reduce((n, row) => n + row.missing.length, 0)} literals that cannot be assigned to the corresponding ExcelTS types. This includes read-only properties and inherited members. It does not prove the direction of assignments in consumer code or validate runtime inputs.`,
  '',
  ...literalDifferences,
  ...(literalDifferences.length ? [''] : []),
  '## Callable member checks',
  '',
  `Checked ${scanned} callable members across declarations, including inherited methods and callable properties. Found ${callGaps.length} matching names where ExcelTS accepts fewer argument counts or exposes a property. Counts combine overloads and treat a rest parameter as unbounded. A property has no call signature. The check excludes constructors, static methods and symbol keys. It does not compare parameter or return types, or establish runtime compatibility.`,
  '',
  ...callGaps
    .sort(([a], [b]) => a.localeCompare(b))
    .map(
      ([name, expected, actual]) =>
        '- `' +
        name +
        '` accepts ' +
        expected +
        ' arguments in ExcelJS. ExcelTS exposes ' +
        (actual === 'property' ? 'a property' : 'a function taking ' + actual + ' arguments') +
        '.',
    ),
  '',
  '## Declared methods on live instances',
  '',
  'The [Node samples](../test/runtime-samples.mjs) cover completed writers and readers as well as document objects. Each row counts named call signatures on the corresponding ExcelJS declaration, once per member. WorksheetWriter uses the Worksheet declaration returned by the streaming writer. Instance and prototype descriptors are checked without invoking getters. A method count measures presence only. An accessor can return a callable value. Constructors, symbol keys and types without a sample are outside this check.',
  '',
  '| Sample | Declared | ExcelJS methods | ExcelTS methods |',
  '| --- | ---: | ---: | ---: |',
  ...[...methodCheck.rows, methodCheck.total].map(
    ({ object, scanned, sourceMethods, candidateMethods }) =>
      '| ' + object + ' | ' + scanned + ' | ' + sourceMethods + ' | ' + candidateMethods + ' |',
  ),
  '',
  `Of the ${methodCheck.total.sourceMethods} methods present in ExcelJS, ${methodCheck.missing} lack a corresponding method in ExcelTS. The [reader comparison](../test/compare-reader-surface.mjs) checks the inherited workbook operations and the two worksheet accessors before or after reading a populated workbook. These counts exclude declaration-only types and members without matching samples.`,
  '',
  'The following members lack an ordinary method descriptor in at least one sample.',
  '',
  ...methodCheck.differences.map(
    ({ object, key, source, target }) =>
      '- `' + object + '.' + key + '` · ExcelJS ' + source + ' · ExcelTS ' + target,
  ),
  '',
  '## Constructors, namespace functions and asynchronous iterators',
  '',
  `Checked ${specialChecks.length} additional call signatures by argument count. Found ${specialChecks.filter((row) => !row.matches).length} with uncovered counts. The [consumer fixture](../test/consumers/constructors.mts) checks representative typed calls. ExcelJS declares Anchor but omits it from the Node exports.`,
  '',
  ...specialChecks.map(
    ({ name, expected, actual }) =>
      '- \`' + name + '\` accepts ' + expected + ' in ExcelJS and ' + actual + ' in ExcelTS.',
  ),
  '',
  '## Primitive call probes',
  '',
  `The [strict call probes](../test/primitive-calls.mjs) compiled ${probes.count} calls against ExcelJS. ExcelTS rejected ${probes.failed.length} of those calls. The probes inspect Workbook, Worksheet, Row, Column, Cell, Range, DefinedNames, CellMatrix, Anchor, IAnchor, Table, TableColumn, Xlsx, Csv, the two streaming readers and the streaming workbook writer. ModelContainer has no upstream declaration. They use fixed argument lists of strings, numbers, booleans, optional undefined and unions, including calls that omit optional parameters. They exclude zero-argument, generic and rest signatures and do not check return types.`,
  '',
  'The [forwarding comparison](../test/compare-cell-forwarding.mjs) checks the optional column in document and streaming worksheets. Both runtimes throw for a numeric row without a column. ExcelTS types that specific call as never. A union of an address and a row number can be forwarded with an optional column.',
  '',
  ...probes.failed.map((label) => '- \`' + label + '\`'),
  ...(probes.failed.length ? [''] : []),
  '## Declared argument lists',
  '',
  `The [forwarding probes](../test/primitive-calls.mjs) found ${totals.signatures} call signatures declared in the ExcelJS entry on the same ${signatures.rows.length} owners, including inherited members and individual overloads. They compiled ${totals.calls} distinct calls against ExcelJS, of which ExcelTS rejected ${totals.failures}. Each call forwards the full declared parameter types and omits optional trailing arguments one at a time. Named library types resolve separately for each library. These calls overlap other probes. They do not check the return type or guarantee that a value built with one library works with the other.`,
  '',
  `Of these calls, ${signatures.dynamic} contain an explicit any in the generated arguments. They give limited evidence about the accepted inputs. Each of Range.decode, Worksheet.mergeCells, Worksheet.mergeCellsWithoutStyle and Worksheet.unMergeCells contributes ten overloads and twelve calls. See the [range fixture](../test/consumers/cells.mts) and [runtime comparison](../test/compare-merge-corners.mjs).`,
  '',
  '| Owner | Signatures | Tested | Calls | Rejected |',
  '| --- | ---: | ---: | ---: | ---: |',
  ...[...signatures.rows, totals].map(
    (row) =>
      '| ' + [row.owner, row.signatures, row.tested, row.calls, row.failures].join(' | ') + ' |',
  ),
  '',
  'Generic and rest signatures are excluded from this count of tested signatures. Separate probes cover the rest parameters and a callback for CellMatrix.map.',
  '',
  ...signatures.excluded.map(({ member, reason }) => '- ' + label(member) + ' · ' + reason),
  '',
  'The following calls failed against ExcelTS. The Node stream parameter in the declaration is printed as the module import by TypeScript.',
  '',
  ...signatures.gaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  '',
  '## Rest parameter calls',
  '',
  `The upstream declaration contains three rest parameters. Compiled ${probes.restCount} calls assigning the result to void across Row.splice, Worksheet.spliceRows and Worksheet.spliceColumns. ExcelTS rejected ${probes.restGaps.length}. Each method is tested with no insertion, a typed insertion, a mixed tuple, a CellValue spread, a spread with undefined entries and a spread of unknown values.`,
  '',
  ...probes.restGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.restGaps.length ? [''] : []),
  'The [runtime comparison](../test/compare-splice-arguments.mjs) checks mixed values and deletions. The [shared fixture](../test/consumers/inserts.mts) demonstrates typed and dynamic spreads.',
  '',
  '## Dynamic array inputs',
  '',
  `Compiled ${probes.arrayCount} assignments and calls with unknown array elements against ExcelJS. ExcelTS rejected ${probes.arrayGaps.length}. The probes cover worksheet appends and inserts, table creation and table row and column edits. The worksheet batch methods each receive both \`unknown[]\` and \`unknown[][]\`.`,
  '',
  ...probes.arrayGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.arrayGaps.length ? [''] : []),
  'The [array comparison](../test/compare-array-inputs.mjs) checks worksheet and table imports through both document readers and second saves.',
  '',
  '## Column definition resets',
  '',
  `Compiled ${probes.resetCount} assignments to Column.defn against ExcelJS. ExcelTS rejected ${probes.resetGaps.length}. The probes cover null, undefined, false, zero, an empty string and an empty definition object.`,
  '',
  ...probes.resetGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.resetGaps.length ? [''] : []),
  'The [reset comparison](../test/compare-column-resets.mjs) checks key bindings, visibility and data from object rows through both writers and readers.',
  '',
  '## Caller-owned matrix rows',
  '',
  `Compiled ${probes.matrixCount} calls to CellMatrix.findRowCell against ExcelJS. ExcelTS rejected ${probes.matrixGaps.length}. The probes cover unknown arrays with either literal flag or a boolean variable and a string array with creation disabled.`,
  '',
  ...probes.matrixGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.matrixGaps.length ? [''] : []),
  'The [matrix array comparison](../test/compare-matrix-arrays.mjs) checks local entries alongside registered names through both readers and second saves.',
  '',
  '## Keyed row inputs',
  '',
  `Compiled ${probes.keyedCount} append and insert calls with keyed rows against ExcelJS. ExcelTS rejected ${probes.keyedGaps.length}. The probes use an Item interface with no index signature, a record of unknown values and batches mixing these objects with arrays. They include readonly and optional fields.`,
  '',
  ...probes.keyedGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.keyedGaps.length ? [''] : []),
  'The [keyed row comparison](../test/compare-keyed-inputs.mjs) checks column mappings and row order through both document readers and second saves.',
  '',
  '## Conditional formatting filters',
  '',
  `Compiled ${probes.filterCount} calls to removeConditionalFormatting against ExcelJS. ExcelTS rejected ${probes.filterGaps.length}. These calls check an index, null, undefined, a three-argument predicate and predicates returning numbers and strings.`,
  '',
  ...probes.filterGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.filterGaps.length ? [''] : []),
  'The [filter comparison](../test/compare-conditional-filters.mjs) checks retained groups and worksheet changes in both writing modes.',
  '',
  '## Explicit callback assignments',
  '',
  `Compiled ${probes.callbackCount} calls with [explicit callback types](../test/primitive-calls.mjs) against ExcelJS. ExcelTS rejected ${probes.callbackGaps.length}. The probes cover worksheet and column keys, row and cell iteration with and without options, formula fills, matrix walks and defined names. Each API type resolves against the library being tested. These samples are separate from the primitive calls and do not cover every callback signature.`,
  '',
  ...probes.callbackGaps.map(({ label: call, code }) => '- ' + label(call) + ' (TS' + code + ')'),
  ...(probes.callbackGaps.length ? [''] : []),
  'The [column key comparison](../test/compare-column-keys.mjs) checks string keys and deletion during a walk. The [callback comparison](../test/compare-callbacks.mjs) checks worksheet and cell iteration, formula coordinates and the address records passed by both runtimes. ExcelJS declares a numeric key and full cells for name and matrix callbacks.',
  '',
  '## Scalar return assignments',
  '',
  `Checked ${probes.resultCount} calls without arguments that return scalar values. Found ${probes.resultGaps.length} differences when assigning each result to the type expected by ExcelJS consumers. The same owner list applies. The type after the arrow is the ExcelJS declaration.`,
  '',
  ...probes.resultGaps.map((label) => '- \`' + label + '\`'),
  ...(probes.resultGaps.length ? [''] : []),
  'See the paired [background tests](COMPATIBILITY.md#images) and [reader getter notes](COMPATIBILITY.md#typescript-migration-fixtures). These three ExcelTS types follow the observed Node runtime.',
  '',
  '## Additional return assignments',
  '',
  `Compiled ${probes.additionalResults.count} additional return assignments on the same 17 owners with zero arguments, sampled primitive arguments or a sheet-qualified location for DefinedNames.addEx. Of the ${probes.additionalResults.count - probes.additionalResults.invalid.length} calls accepted by ExcelTS, ${probes.additionalResults.failed.length} fail when assigned to the destination type shown below. API names resolve against each package separately.`,
  '',
  'The following counts describe exclusions within the sampled calls. Calls requiring other arguments remain untested. Overloads are included only when all their signatures share a return type.',
  '',
  ...Object.entries(probes.additionalResults.excluded).map(
    ([reason, n]) => '- ' + n + (n === 1 ? ' call with ' : ' calls with ') + reason,
  ),
  '',
  `The following result assignments failed after a successful call check. Widening the destination with undefined resolves ${probes.additionalResults.optional} of these assignments.`,
  '',
  ...probes.additionalResults.failed.map(
    ({ label, code, optional }) =>
      '- `' + label + '` (TS' + code + ')' + (optional ? ' · accepts undefined' : ''),
  ),
  '',
  'The [paired runtime checks](../test/compare-return-records.mjs) cover the failed destinations. Both libraries return tables directly, use numeric image IDs and produce named address records. Some lookups can return undefined. The ExcelJS streaming reader lacks the getImage method inherited in its declarations. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).',
  '',
  '## Scalar property reads',
  '',
  `Checked ${probes.readCount} scalar property reads on the same 17 types. Found ${probes.readGaps.length} incompatible assignments to the ExcelJS type shown after the arrow. The probes include string and numeric literals, booleans, null, undefined and unions of these types. They exclude enum members, object types and writes. Each assignment must first compile against ExcelJS.`,
  '',
  ...probes.readGaps.map((label) => {
    const member = label.split(' → ')[0];
    const type = candidate.properties.get(member);
    const actual = type
      ? checker.typeToString(type, undefined, ts.TypeFormatFlags.NoTruncation)
      : 'absent';
    return '- `' + label + '` in ExcelJS, `' + actual + '` in ExcelTS';
  }),
  ...(probes.readGaps.length ? [''] : []),
  'The [paired probe](../test/compare-scalar-reads.mjs) covers the same members on fresh and edited objects and checks XLSX transfers. See the [consumer fixture](../test/consumers/scalars.mts) and [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).',
  '',
  '## Scalar property writes',
  '',
  `The same ${probes.readCount} property types were used as assignment inputs. TypeScript identified ${probes.readonlyCount} read-only ExcelJS properties. Of the remaining ${probes.writeCount} assignments accepted by ExcelJS, ExcelTS rejected ${probes.writeGaps.length}. Each check supplies the entire declared read type, including undefined for optional fields under the default strict settings. Setter-only alternatives, object values and enum types are outside this check.`,
  '',
  ...probes.writeGaps.map(
    ({ label, code }) =>
      '- `' +
      label +
      '` in ExcelJS, ' +
      (code === 2540 ? 'read-only' : 'TS' + code) +
      ' in ExcelTS',
  ),
  ...(probes.writeGaps.length ? [''] : []),
  'The [image anchor comparison](../test/compare-anchor-edits.mjs) checks coordinate edits on image placements. The [paired runtime probe](../test/compare.mjs) checks strict-mode writes to computed addresses and range properties, optional cell labels and clearing outlines. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).',
  '',
  '## Additional record assignments',
  '',
  `Checked ${fields.length} scalar reads and ${recordWrites.length} writable fields on ${records.size} additional types. ExcelTS rejected ${badReads.length} reads that compile against ExcelJS. ` +
    (badWrites.length === 0
      ? `All ${recordWrites.length} writes passed.`
      : `ExcelTS rejected ${badWrites.length} ${badWrites.length === 1 ? 'write' : 'writes'}. The number of rejected writes to read-only properties is ${badWrites.filter((field) => field.writeError === 2540).length}. Other write failures include their TypeScript diagnostic code.`),
  '',
  'These probes cover configuration records, public models and other declarations outside the 17 runtime owners above. They include fields declared in the ExcelJS entry file, including inherited ExcelJS fields, and skip incidental members of built-in types. Each read assigns the property to its ExcelJS scalar type. Each write assigns the complete ExcelJS scalar type to the property. Related types can expose the same field. Counts describe compiler checks and do not establish runtime behavior or the number of missing features.',
  '',
  ...[...records.keys()].sort().map((owner) => {
    const group = records.get(owner);
    const reads = affected(group, 'readError');
    const writes = affected(group, 'writeError');
    const count = group.filter((field) => !field.readonly).length;
    return (
      '- ' +
      label(owner) +
      ' · ' +
      group.length +
      (group.length === 1 ? ' read' : ' reads') +
      ', ' +
      count +
      (count === 1 ? ' write.' : ' writes.') +
      (reads ? ' Read gaps affect ' + reads + '.' : '') +
      (writes ? ' Write gaps affect ' + writes + '.' : '') +
      (!reads && !writes ? ' All passed.' : '')
    );
  }),
  '',
  '## Scalar reads after allowing missing values',
  '',
  `Compiled all ${readVariants.count} property reads twice more against each library. The first extra assignment allows undefined in addition to the ExcelJS type. The second also allows null. The three counts in each group are mutually exclusive. All original strict assignments remain in the inventory above.`,
  '',
  readSummary(readVariants.owners, 'The 17 runtime owners'),
  readSummary(readVariants.records, 'The additional records'),
  '',
  `The [runtime comparison](../test/compare-record-reads.mjs) covers the ${otherReads.length} fields that still fail after adding undefined. The other ${differences.length - otherReads.length} original read differences pass with undefined alone. These checks concern declarations. A missing value in a real workbook still needs a guard or a default.`,
  '',
  ...otherReads.map(describeRead),
  '',
  '## Object property assignments',
  '',
  ...objectReport(probes.objects),
  '',
  '## Reproduce',
  '',
  'Install ExcelJS 4.4.0 and TypeScript 5.9.3 in a separate npm prefix. Build ExcelTS and run `node test/api-inventory.mjs "$prefix"`. Pass a second prefix for TypeScript if the tools are installed separately. TypeScript 5 supplies the compiler API for this isolated check. The project build uses the compiler pinned in package.json.',
  '',
];
const report = await format(lines.join('\n'), { parser: 'markdown' });
if (process.env.CHECK_INVENTORY) {
  const actual = readFileSync('docs/API-GAPS.md', 'utf8').split('\n');
  const generated = report.split('\n');
  const index = generated.findIndex((line, i) => line !== actual[i]);
  if (index !== -1 || actual.length !== generated.length) {
    const number = index === -1 ? generated.length + 1 : index + 1;
    throw new Error('Regenerate docs/API-GAPS.md. First difference at line ' + number);
  }
} else process.stdout.write(report);

function objectReport(fields) {
  assert.equal(fields.length, 83, 'Review the ExcelJS 4.4.0 object property inventory');
  const errors = fields.filter((item) => item.read !== 'pass');
  const writes = fields.filter((item) => !item.readonly);
  const failures = writes.filter((item) => item.write);
  const readonlyWrites = failures.filter((item) => item.write === 2540).length;
  for (const member of [
    'Cell.note',
    'Cell.dataValidation',
    'Worksheet.pageSetup',
    'Cell.model',
    'Row.model',
    'Worksheet.model',
    'Workbook.model',
    'Anchor.worksheet',
    'stream.xlsx.WorkbookReader.model',
    'stream.xlsx.WorkbookWriter.model',
    'stream.xlsx.WorkbookWriter.worksheets',
    'stream.xlsx.WorkbookReader.worksheets',
  ]) {
    const assignment = writes.find((item) => item.member === member);
    assert.ok(assignment && !assignment.write, member);
  }
  const nullable = errors.filter((item) => item.read === 'null').length;
  for (const owner of ['Workbook', 'stream.xlsx.WorkbookReader', 'stream.xlsx.WorkbookWriter']) {
    const calendar = fields.find((item) => item.member === owner + '.properties');
    assert.ok(calendar && !calendar.readonly && !calendar.write && calendar.read === 'pass', owner);
  }
  return [
    `Across the same 17 runtime owners, ${fields.length} declared non-callable properties have at least one object type in the union. These include arrays and Dates. Of ${errors.length} incompatible reads, ${errors.filter((f) => f.read === 'undefined').length} pass when the destination allows undefined. ${nullable ? nullable + ' more pass when it also allows null.' : 'Allowing null as well resolves no further differences.'} The other ${errors.filter((f) => f.read.startsWith('TS')).length} need additional changes.`,
    '',
    `ExcelJS accepts ${writes.length} writes and marks ${fields.length - writes.length} properties readonly. ExcelTS rejects ${failures.length} of those writes, including ${readonlyWrites} to readonly properties. A diagnostic code in the table refers to the strict assignment.`,
    '',
    'The probes import the original ExcelJS types and use indexed access for the expected read type and the input to each setter. For example, a consumer can pass a value of type `Reference.Worksheet["columns"]` to the replacement worksheet. A failed structural comparison can come from nested model members, recursive workbook references or private class fields. It does not establish that a runtime member is missing. See [migration guidance](COMPATIBILITY.md#typescript-migration-fixtures).',
    '',
    '| Property | Read | Write |',
    '| --- | --- | --- |',
    ...fields.map(
      ({ member, read, readonly, write }) =>
        `| \`${member}\` | ${read} | ${readonly ? 'readonly upstream' : write ? 'TS' + write : 'pass'} |`,
    ),
  ];
}
