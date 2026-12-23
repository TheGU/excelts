// Probe real call expressions. Comparing individual parameter types would
// incorrectly accept a union argument split across incompatible overloads.
import assert from 'node:assert/strict';
import { resolve } from 'node:path';

const owners = new Set([
  'Workbook',
  'Worksheet',
  'Row',
  'Column',
  'Cell',
  'Range',
  'DefinedNames',
  'CellMatrix',
  'Anchor',
  'IAnchor',
  'Table',
  'TableColumn',
  'Xlsx',
  'Csv',
  'stream.xlsx.WorkbookReader',
  'stream.xlsx.WorkbookWriter',
  'stream.xlsx.WorksheetReader',
]);

function choices(ts, type, allowNull = false) {
  const atoms = new Set();
  for (const part of type.isUnion() ? type.types : [type]) {
    if (part.flags & ts.TypeFlags.EnumLiteral) return;
    if (part.isStringLiteral() || part.isNumberLiteral()) atoms.add(JSON.stringify(part.value));
    else if (part.flags & ts.TypeFlags.String) atoms.add('string');
    else if (part.flags & ts.TypeFlags.Number) atoms.add('number');
    else if (part.flags & ts.TypeFlags.BooleanLike) atoms.add('boolean');
    else if (part.flags & ts.TypeFlags.Undefined) atoms.add('undefined');
    else if (allowNull && part.flags & ts.TypeFlags.Null) atoms.add('null');
    else return;
  }
  const types = [...atoms].sort();
  const defined = types.filter((t) => t !== 'undefined');
  if (defined.length > 1 && atoms.has('undefined')) atoms.add(defined.join(' | '));
  atoms.add(types.join(' | '));
  return [...atoms];
}

// Only emit closed scalar types in the generated consumer. Compare the
// assignment from a property read or method result to the upstream type.
function scalarResults(ts, checker, properties, declared) {
  const records = new Map();
  const results = new Map();
  const reads = new Map();
  for (const [member, type] of properties) {
    const dot = member.lastIndexOf('.');
    const owner = member.slice(0, dot),
      method = member.slice(dot + 1);
    if (!owners.has(owner)) {
      if (!declared.has(member) || !choices(ts, type, true)) continue;
      // Print each atom separately. A union like DataValidationOperator |
      // undefined would otherwise leak an unqualified alias into the fixture.
      const parts = type.isUnion() ? type.types : [type];
      const expected = parts
        .map((part) =>
          checker.typeToString(
            part,
            undefined,
            ts.TypeFormatFlags.InTypeAlias | ts.TypeFormatFlags.NoTruncation,
          ),
        )
        .join(' | ');
      records.set(member + ' → ' + expected, { owner, method, expected });
      continue;
    }
    if (choices(ts, type, true)) {
      const expected = checker.typeToString(
        type,
        undefined,
        ts.TypeFormatFlags.InTypeAlias | ts.TypeFormatFlags.NoTruncation,
      );
      reads.set(member + ' → ' + expected, { owner, method, expected });
      continue;
    }
    const signature = checker
      .getNonNullableType(type)
      .getCallSignatures()
      .find((sig) => sig.minArgumentCount === 0 && !sig.typeParameters);
    if (!signature) continue;
    const returned = signature.getReturnType();
    if (!choices(ts, returned)) continue;
    const expected = checker.typeToString(returned, undefined, ts.TypeFormatFlags.InTypeAlias);
    results.set(member + '() → ' + expected, { owner, method, args: [], expected });
  }
  return { returns: results, reads, records };
}

function samples(ts, checker, properties) {
  const cases = new Map();
  for (const [member, type] of properties) {
    const dot = member.lastIndexOf('.');
    const owner = member.slice(0, dot),
      method = member.slice(dot + 1);
    if (!owners.has(owner)) continue;
    for (const signature of checker.getNonNullableType(type).getCallSignatures()) {
      if (
        signature.typeParameters ||
        signature.parameters.some((p) => p.valueDeclaration?.dotDotDotToken)
      )
        continue;
      let prefixes = [[]];
      for (const [index, parameter] of signature.parameters.entries()) {
        const choicesAtIndex = choices(
          ts,
          checker.getTypeOfSymbolAtLocation(parameter, parameter.valueDeclaration),
        );
        if (!choicesAtIndex) break;
        prefixes = prefixes.flatMap((args) => choicesAtIndex.map((arg) => [...args, arg]));
        if (prefixes.length > 128) throw new Error('Review primitive call expansion for ' + member);
        if (index + 1 < signature.minArgumentCount) continue;
        for (const args of prefixes) {
          const label = member + '(' + args.join(', ') + ')';
          cases.set(label, { owner, method, args });
        }
      }
    }
  }
  return cases;
}

// A migration changes the package import, including the names used in the
// destination type. Avoid comparing nominal classes from different packages.
// Only combine overloads when every signature has the same return type.
function returnAssignments(ts, checker, properties, input, cases, scalar) {
  const calls = new Map(cases);
  const location = 'API.Location & { sheetName: string }';
  calls.set('DefinedNames.addEx(' + location + ', string)', {
    owner: 'DefinedNames',
    method: 'addEx',
    args: [location, 'string'],
  });
  const assignments = new Map();
  const excluded = new Map();
  const moduleName = input.replaceAll('\\', '/').replace(/\.d\.ts$/, '');
  const qualifier = 'import(' + JSON.stringify(moduleName) + ').';
  for (const [member, type] of properties) {
    const dot = member.lastIndexOf('.');
    const owner = member.slice(0, dot),
      method = member.slice(dot + 1);
    if (!owners.has(owner)) continue;
    const signatures = checker.getNonNullableType(type).getCallSignatures();
    if (signatures.some((sig) => sig.minArgumentCount === 0 && !sig.typeParameters))
      calls.set(member + '()', { owner, method, args: [] });
  }
  for (const [call, sample] of calls) {
    const member = sample.owner + '.' + sample.method;
    const type = properties.get(member);
    const signatures = checker.getNonNullableType(type).getCallSignatures();
    const destinations = new Set(
      signatures.map((sig) =>
        checker
          .typeToString(
            sig.getReturnType(),
            undefined,
            ts.TypeFormatFlags.UseFullyQualifiedType | ts.TypeFormatFlags.NoTruncation,
          )
          .replaceAll(qualifier, 'API.'),
      ),
    );
    if (destinations.size !== 1 || signatures.some((sig) => sig.typeParameters)) {
      excluded.set(call, 'generic or ambiguous overloads');
      continue;
    }
    const [expected] = destinations;
    if (['void', 'any', 'unknown'].includes(expected)) {
      excluded.set(call, 'void, any or unknown');
      continue;
    }
    if (expected.includes('import(')) {
      excluded.set(call, 'an external type');
      continue;
    }
    const label = call + ' → ' + expected;
    if (scalar.has(label)) {
      excluded.set(call, 'an existing scalar return check');
      continue;
    }
    assignments.set(label, { ...sample, expected, call });
  }
  assert.equal(calls.size, assignments.size + excluded.size);
  assert.ok(assignments.has('Worksheet.getTables() → [API.Table, void][]'));
  assert.ok(assignments.has('CellMatrix.getCell(string) → API.Cell'));
  assert.ok(assignments.has('Workbook.getWorksheet() → API.Worksheet | undefined'));
  assert.ok(assignments.has('DefinedNames.addEx(' + location + ', string) → API.Cell'));
  assert.ok(excluded.has('Worksheet.getBackgroundImageId()'));
  return { calls, assignments, excluded };
}

// Compile the argument types a consumer could forward unchanged from each
// overload. Keep these separate from probes of individual scalar alternatives.
function declaredCalls(ts, checker, properties, input, declared) {
  const calls = new Map();
  const coverage = new Map(
    [...owners].map((owner) => [owner, { owner, signatures: 0, tested: 0, calls: 0, failures: 0 }]),
  );
  const excluded = [];
  const ranges = new Set([
    'Range.decode',
    'Worksheet.mergeCells',
    'Worksheet.mergeCellsWithoutStyle',
    'Worksheet.unMergeCells',
  ]);
  const moduleName = input.replaceAll('\\', '/').replace(/\.d\.ts$/, '');
  const qualifier = 'import(' + JSON.stringify(moduleName) + ').';
  let dynamic = 0;
  for (const [member, type] of properties) {
    const dot = member.lastIndexOf('.');
    const owner = member.slice(0, dot),
      method = member.slice(dot + 1);
    if (!owners.has(owner) || !declared.has(member)) continue;
    const row = coverage.get(owner);
    const signatures = checker.getNonNullableType(type).getCallSignatures();
    if (ranges.has(member))
      assert.equal(signatures.length, 10, 'Review range overloads for ' + member);
    for (const sig of signatures) {
      row.signatures++;
      if (sig.typeParameters || sig.parameters.some((p) => p.valueDeclaration?.dotDotDotToken)) {
        excluded.push({ member, reason: sig.typeParameters ? 'generic' : 'rest' });
        continue;
      }
      const full = sig.parameters.map((p) =>
        checker
          .typeToString(
            checker.getTypeOfSymbolAtLocation(p, p.valueDeclaration),
            undefined,
            ts.TypeFormatFlags.UseFullyQualifiedType | ts.TypeFormatFlags.NoTruncation,
          )
          .replaceAll(qualifier, 'API.'),
      );
      row.tested++;
      for (let n = sig.minArgumentCount; n <= full.length; n++) {
        const args = full.slice(0, n);
        const label = member + '(' + args.join(', ') + ')';
        if (calls.has(label)) continue;
        if (args.some((arg) => /\bany\b/.test(arg))) dynamic++;
        calls.set(label, { owner, method, args });
        row.calls++;
      }
    }
  }
  for (const member of ranges) {
    const forms = [...calls.keys()].filter((label) => label.startsWith(member + '('));
    assert.equal(
      forms.length,
      12,
      'Expected ten overloads with two optional sheet names for ' + member,
    );
    assert.ok(calls.has(member + '(API.Range)'));
    assert.ok(calls.has(member + '([number, number, number, number, string])'));
  }
  assert.equal(
    calls.size,
    [...coverage.values()].reduce((n, row) => n + row.calls, 0),
  );
  return { calls, coverage, excluded, dynamic };
}

// The upstream rest parameters use any. Probe concrete tuples and
// variable-length spreads separately, preserving each package's CellValue.
function restCalls(ts, file) {
  const methods = [];
  function visit(node) {
    if (ts.isParameter(node) && node.dotDotDotToken) {
      const method = node.parent;
      assert.ok(ts.isMethodSignature(method), 'Classify new rest declarations');
      methods.push(method.parent.name.text + '.' + method.name.text);
    }
    ts.forEachChild(node, visit);
  }
  visit(file);
  assert.deepEqual(methods.sort(), [
    'Row.splice',
    'Worksheet.spliceColumns',
    'Worksheet.spliceRows',
  ]);
  const calls = new Map();
  for (const member of methods) {
    const [owner, method] = member.split('.');
    const cells = [
      'string',
      'number',
      'boolean',
      'Date',
      'null',
      'undefined',
      '{ formula: string; result: number }',
    ];
    const unit = (type) => (owner === 'Row' ? type : type + '[]');
    const mixed = owner === 'Row' ? cells : ['[' + cells.join(', ') + ']', 'API.CellValue[]'];
    const tails = [
      [],
      [unit('API.CellValue')],
      mixed,
      ['...' + unit('API.CellValue') + '[]'],
      ['...' + unit('(API.CellValue | undefined)') + '[]'],
      ['...' + unit('unknown') + '[]'],
    ];
    for (const tail of tails) {
      const args = ['number', 'number', ...tail];
      calls.set(member + '(' + args.join(', ') + ')', { owner, method, args, expected: 'void' });
    }
  }
  return calls;
}

// Exercise untyped imports separately from ExcelJS's own any[] parameters.
// Row batches may arrive either as unknown arrays or as arrays of unknown rows.
function arrayInputs() {
  const calls = new Map();
  function add(owner, method, ...args) {
    calls.set(owner + '.' + method + '(' + args.join(', ') + ')', { owner, method, args });
  }
  add('Worksheet', 'addRow', 'unknown[]');
  add('Worksheet', 'insertRow', 'number', 'unknown[]');
  for (const rows of ['unknown[]', 'unknown[][]']) {
    add('Worksheet', 'addRows', rows);
    add('Worksheet', 'insertRows', 'number', rows);
  }
  add('Table', 'addRow', 'unknown[]');
  add('Table', 'addColumn', 'API.TableColumnProperties', 'unknown[]', 'number');
  const options =
    '{ name: string; ref: string; columns: API.TableColumnProperties[]; rows: unknown[][] }';
  add('Worksheet', 'addTable', options);
  calls.set('TableProperties ← ' + options, { expected: 'API.TableProperties', input: options });
  return calls;
}

// ExcelJS declares any[] for caller-owned rows. Check untyped imports and
// a typed read separately from the live matrix views.
function matrixRows() {
  const owner = 'CellMatrix';
  const method = 'findRowCell';
  const calls = new Map();
  for (const [row, flag] of [
    ['unknown[]', 'true'],
    ['unknown[]', 'false'],
    ['unknown[]', 'boolean'],
    ['string[]', 'false'],
  ]) {
    const args = [row, 'API.Address', flag];
    calls.set(`${owner}.${method}(${args.join(', ')})`, { owner, method, args });
  }
  return calls;
}

// An interface does not acquire a string index signature like an object literal.
// Use its name in the generated calls so this migration case remains visible.
function keyedInputs() {
  const calls = new Map();
  function add(method, ...args) {
    calls.set('Worksheet.' + method + '(' + args.join(', ') + ')', {
      owner: 'Worksheet',
      method,
      args,
    });
  }
  const rows = ['Item', 'Record<string, unknown>'];
  for (const row of rows) {
    add('addRow', row);
    add('insertRow', 'number', row);
  }
  for (const batch of [
    ...rows.map((row) => row + '[]'),
    '(Item | API.CellValue[])[]',
    '(Record<string, unknown> | unknown[])[]',
  ]) {
    add('addRows', batch);
    add('insertRows', 'number', batch);
  }
  return calls;
}

// The published declaration uses any. Check the values that select each
// branch, including all three arguments exposed by Array.prototype.filter.
function conditionalFilters() {
  const owner = 'Worksheet';
  const method = 'removeConditionalFormatting';
  const group = 'API.ConditionalFormattingOptions';
  const filters = [
    'number',
    'null',
    'undefined',
    `(group: ${group}, index: number, groups: ${group}[]) => boolean`,
    `(group: ${group}) => number`,
    `(group: ${group}) => string`,
  ];
  return new Map(
    filters.map((filter) => [`${owner}.${method}(${filter})`, { owner, method, args: [filter] }]),
  );
}

// Consumer callbacks with explicit ExcelJS parameter annotations. Resolve the
// named types against each library separately, as a migrating project would.
function callbackCalls() {
  const calls = new Map();
  function add(owner, method, ...args) {
    const label = owner + '.' + method + '(' + args.join(', ') + ')';
    calls.set(label, { owner, method, args });
  }
  add('Workbook', 'eachSheet', '(sheet: API.Worksheet, id: number) => void');
  add('Worksheet', 'eachColumnKey', '(column: API.Column, index: number) => void');
  for (const [owner, method, callback] of [
    ['Worksheet', 'eachRow', '(row: API.Row, rowNumber: number) => void'],
    ['Row', 'eachCell', '(cell: API.Cell, colNumber: number) => void'],
    ['Column', 'eachCell', '(cell: API.Cell, rowNumber: number) => void'],
  ]) {
    add(owner, method, callback);
    add(owner, method, '{ includeEmpty: boolean }', callback);
  }
  add(
    'Worksheet',
    'fillFormula',
    'string',
    'string',
    '(row: number, col: number) => string | number',
  );
  add('CellMatrix', 'forEach', '(cell: API.Cell) => void');
  add('CellMatrix', 'map', '(cell: API.Cell) => string');
  add('DefinedNames', 'forEach', '(name: string, cell: API.Cell) => void');
  return calls;
}

// Keep upstream object types intact. Reprinting a type like Worksheet or
// Partial<Font> against the replacement module would compare it to itself.
function objectProperties(ts, checker, properties, declared) {
  const fields = [];
  for (const [member, type] of properties) {
    const split = member.lastIndexOf('.');
    const owner = member.slice(0, split);
    const method = member.slice(split + 1);
    if (!owners.has(owner) || !declared.has(member)) continue;
    if (checker.getNonNullableType(type).getCallSignatures().length) continue;
    const alternatives = type.isUnion() ? type.types : [type];
    if (!alternatives.some((part) => part.flags & ts.TypeFlags.Object)) continue;
    const expected = `Reference.${owner}[${JSON.stringify(method)}]`;
    fields.push({ member, owner, method, expected });
  }
  return fields;
}

// Build against each declaration entry without writing temporary
// source into the checkout. Each probe occupies one line for diagnostic mapping.
function check(ts, entry, cases, reference) {
  const file = resolve('test/primitive-probes.mts');
  const options = {
    target: ts.ScriptTarget.ES2022,
    module: ts.ModuleKind.NodeNext,
    strict: true,
    noEmit: true,
    skipLibCheck: true,
    types: ['node'],
    paths: { exceljs: [entry], 'exceljs-reference': [reference] },
  };
  const lines = [
    "import type * as API from 'exceljs';",
    "import type * as Reference from 'exceljs-reference';",
    'interface Item { readonly sku: string; qty: number; active?: boolean; at: Date }',
  ];
  const firstProbe = lines.length;
  for (const [i, { owner, method, args, expected, write, input }] of [
    ...cases.values(),
  ].entries()) {
    if (input) {
      lines.push(`declare const a${i}: ${input}; const result${i}: ${expected} = a${i};`);
      continue;
    }
    if (write) {
      lines.push(
        `declare const o${i}: API.${owner}; declare const value${i}: ${write}; o${i}.${method} = value${i};`,
      );
      continue;
    }
    const assignment = expected ? `const result${i}: ${expected} = ` : '';
    const parameters = args ? `declare const a${i}: [${args.join(', ')}]; ` : '';
    const call = args ? `(...a${i})` : '';
    lines.push(
      `declare const o${i}: API.${owner}; ${parameters}${assignment}o${i}.${method}${call};`,
    );
  }
  const source = ts.createSourceFile(file, lines.join('\n'), options.target, true);
  const host = ts.createCompilerHost(options);
  const load = host.getSourceFile.bind(host);
  host.getSourceFile = (name, ...rest) => (name === file ? source : load(name, ...rest));
  const program = ts.createProgram([file], options, host);
  assert.equal(program.getSourceFile(file), source);
  assert.equal(program.getSyntacticDiagnostics(source).length, 0);
  const labels = [...cases.keys()];
  const failed = new Map();
  for (const diagnostic of program.getSemanticDiagnostics(source)) {
    const index = source.getLineAndCharacterOfPosition(diagnostic.start).line - firstProbe;
    assert.ok(labels[index], ts.flattenDiagnosticMessageText(diagnostic.messageText, ' '));
    if (failed.get(labels[index]) === 2540 || !failed.has(labels[index]))
      failed.set(labels[index], diagnostic.code);
  }
  return failed;
}

export function primitiveCalls(ts, program, properties, input, output, declared) {
  const checker = program.getTypeChecker();
  const cases = samples(ts, checker, properties);
  assert.ok(cases.has('Worksheet.getCell(number | string, number | string)'));
  assert.ok(cases.has('Worksheet.getCell(string, undefined)'));
  assert.ok(cases.has('Range.decode(number, number, number, number)'));
  const { returns, reads, records } = scalarResults(ts, checker, properties, declared);
  assert.ok(returns.has('Worksheet.getBackgroundImageId() → string'));
  assert.ok(reads.has('Row.dimensions → number'), 'Expected the ExcelJS property assignment');
  assert.ok(reads.has('stream.xlsx.WorkbookReader.title → string'));
  assert.ok(reads.has('Cell.col → string'));
  assert.ok(reads.has('TableColumn.filterButton → boolean'));
  assert.ok(cases.has('stream.xlsx.WorkbookWriter.getWorksheet(number)'));
  assert.ok(cases.has('Table.getColumn(number)'));
  assert.ok(reads.has('Worksheet.rowCount → number'));
  const fixed = declaredCalls(ts, checker, properties, input, declared);
  const callbacks = callbackCalls();
  const arrays = arrayInputs();
  const matrix = matrixRows();
  // ExcelJS declares defn as any. Check the reset values independently
  // from normal definitions because they retain worksheet key bindings.
  const resets = new Map(
    ['null', 'undefined', 'false', '0', "''", '{}'].map((write) => [
      'Column.defn ← ' + write,
      { owner: 'Column', method: 'defn', write },
    ]),
  );
  const keyed = keyedInputs();
  const filters = conditionalFilters();
  const rest = restCalls(ts, program.getSourceFile(input));
  const extra = returnAssignments(ts, checker, properties, input, cases, returns);
  const all = new Map([
    ...[...fixed.calls].map(([label, sample]) => ['signature ' + label, sample]),
    ...extra.calls,
    ...extra.assignments,
    ...callbacks,
    ...arrays,
    ...matrix,
    ...resets,
    ...keyed,
    ...filters,
    ...rest,
    ...returns,
    ...reads,
    ...records,
  ]);
  for (const [label, sample] of extra.assignments) {
    all.set('optional ' + label, { ...sample, expected: '(' + sample.expected + ') | undefined' });
  }
  const writes = new Map();
  // Also compile the original read expression against successively wider
  // destinations. No casts or changes to the strict assignment are involved.
  const propertiesRead = new Map([...reads, ...records]);
  for (const [read, property] of propertiesRead) {
    const { owner, method, expected } = property;
    all.set('optional ' + read, { ...property, expected: expected + ' | undefined' });
    all.set('nullable ' + read, { ...property, expected: expected + ' | undefined | null' });
    const label = `${owner}.${method} ← ${expected}`;
    writes.set(label, { owner, method, write: expected });
  }
  const objects = objectProperties(ts, checker, properties, declared);
  const objectWrites = new Map();
  for (const { member, owner, method, expected } of objects) {
    all.set('object ' + member, { owner, method, expected });
    all.set('optional object ' + member, { owner, method, expected: expected + ' | undefined' });
    all.set('nullable object ' + member, {
      owner,
      method,
      expected: expected + ' | undefined | null',
    });
    objectWrites.set('set ' + member, { owner, method, write: expected });
  }
  // Only discard actual readonly assignments, never a failed import or malformed probe.
  const excluded = check(ts, input, new Map([...all, ...writes, ...objectWrites]), input);
  for (const [label, code] of excluded) {
    assert.ok(
      writes.has(label) || objectWrites.has(label),
      'Generated probe must compile against ExcelJS: ' + label,
    );
    assert.equal(code, 2540, 'Expected a readonly property: ' + label);
    writes.delete(label);
    objectWrites.delete(label);
  }
  assert.ok(writes.has('Workbook.title ← string'));
  for (const field of ['col', 'row', 'nativeCol', 'nativeRow', 'nativeColOff', 'nativeRowOff'])
    assert.ok(writes.has('Anchor.' + field + ' ← number'));
  assert.ok(writes.has('Row.outlineLevel ← number | undefined'));
  assert.ok(writes.has('Cell.sheetName ← string | undefined'));
  assert.ok(excluded.has('Worksheet.rowCount ← number'));
  const diagnostics = check(ts, output, new Map([...all, ...writes, ...objectWrites]), input);
  // Keep the 17 runtime owners separate from option and model declarations.
  // Related aliases can expose the same field, so retain the owning type.
  const fields = [];
  const runtimeWrites = new Map([...writes].filter(([, field]) => owners.has(field.owner)));
  for (const [read, { owner, method, expected }] of records) {
    const write = owner + '.' + method + ' ← ' + expected;
    const readonly = excluded.has(write);
    assert.equal(writes.has(write), !readonly);
    fields.push({
      owner,
      method,
      readonly,
      readError: diagnostics.get(read),
      writeError: diagnostics.get(write),
    });
  }
  const readVariants = { count: propertiesRead.size, owners: [], records: [] };
  for (const [read, { owner, method, expected }] of propertiesRead) {
    const strict = diagnostics.has(read);
    const optional = diagnostics.has('optional ' + read);
    const nullable = diagnostics.has('nullable ' + read);
    assert.ok(!optional || strict, 'Unexpected optional read failure: ' + read);
    assert.ok(!nullable || optional, 'Unexpected nullable read failure: ' + read);
    if (!strict) continue;
    const result = reads.has(read) ? readVariants.owners : readVariants.records;
    result.push({
      member: owner + '.' + method,
      expected,
      reason: nullable ? 'present' : optional ? 'null' : 'undefined',
    });
  }
  const additionalResults = {
    count: extra.assignments.size,
    excluded: {},
    invalid: [],
    optional: 0,
    failed: [],
  };
  for (const reason of extra.excluded.values())
    additionalResults.excluded[reason] = (additionalResults.excluded[reason] ?? 0) + 1;
  for (const [label, { call }] of extra.assignments) {
    if (diagnostics.has(call)) {
      additionalResults.invalid.push(call);
    } else if (diagnostics.has(label)) {
      const optional = !diagnostics.has('optional ' + label);
      if (optional) additionalResults.optional++;
      additionalResults.failed.push({ label, code: diagnostics.get(label), optional });
    } else assert.ok(!diagnostics.has('optional ' + label));
  }
  assert.deepEqual(
    additionalResults.invalid,
    [...cases.keys()].filter((key) => diagnostics.has(key)),
  );
  const failures = [...diagnostics.keys()];
  const gapsFor = (samples) =>
    failures
      .filter((key) => samples.has(key))
      .map((label) => ({ label, code: diagnostics.get(label) }));
  const signatureGaps = [];
  for (const [label, { owner }] of fixed.calls) {
    const code = diagnostics.get('signature ' + label);
    if (!code) continue;
    fixed.coverage.get(owner).failures++;
    signatureGaps.push({ label, code });
  }

  return {
    signatures: {
      rows: [...fixed.coverage.values()],
      excluded: fixed.excluded,
      dynamic: fixed.dynamic,
      gaps: signatureGaps,
    },
    objects: objects.map(({ member }) => {
      const read = diagnostics.get('object ' + member);
      const optional = diagnostics.has('optional object ' + member);
      const nullable = diagnostics.has('nullable object ' + member);
      assert.ok(!optional || read);
      assert.ok(!nullable || optional);
      return {
        member,
        read: !read ? 'pass' : nullable ? 'TS' + read : optional ? 'null' : 'undefined',
        readonly: excluded.has('set ' + member),
        write: diagnostics.get('set ' + member),
      };
    }),
    readVariants,
    additionalResults,
    filterCount: filters.size,
    filterGaps: gapsFor(filters),
    keyedCount: keyed.size,
    keyedGaps: gapsFor(keyed),
    resetCount: resets.size,
    resetGaps: gapsFor(resets),
    matrixCount: matrix.size,
    matrixGaps: gapsFor(matrix),
    arrayCount: arrays.size,
    arrayGaps: gapsFor(arrays),
    restCount: rest.size,
    restGaps: gapsFor(rest),
    callbackCount: callbacks.size,
    callbackGaps: gapsFor(callbacks),
    writeCount: runtimeWrites.size,
    readonlyCount: reads.size - runtimeWrites.size,
    fields,
    writeGaps: gapsFor(runtimeWrites),
    count: cases.size,
    failed: failures.filter((key) => cases.has(key)),
    readCount: reads.size,
    readGaps: failures.filter((key) => reads.has(key)),
    resultCount: returns.size,
    resultGaps: failures.filter((key) => returns.has(key)),
  };
}
