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
]);

function choices(ts, type) {
  const atoms = new Set();
  for (const part of type.isUnion() ? type.types : [type]) {
    if (part.flags & ts.TypeFlags.EnumLiteral) return;
    if (part.isStringLiteral() || part.isNumberLiteral()) atoms.add(JSON.stringify(part.value));
    else if (part.flags & ts.TypeFlags.String) atoms.add('string');
    else if (part.flags & ts.TypeFlags.Number) atoms.add('number');
    else if (part.flags & ts.TypeFlags.BooleanLike) atoms.add('boolean');
    else if (part.flags & ts.TypeFlags.Undefined) atoms.add('undefined');
    else return;
  }
  const types = [...atoms].sort();
  const defined = types.filter((t) => t !== 'undefined');
  if (defined.length > 1 && atoms.has('undefined')) atoms.add(defined.join(' | '));
  atoms.add(types.join(' | '));
  return [...atoms];
}

function samples(ts, checker, properties) {
  const cases = new Map();
  for (const [member, type] of properties) {
    const [owner, method] = member.split('.');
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

// Build against each declaration entry in isolation, without writing temporary
// source into the checkout. Each probe occupies one line for diagnostic mapping.
function check(ts, entry, cases) {
  const file = resolve('test/primitive-probes.mts');
  const options = {
    target: ts.ScriptTarget.ES2022,
    module: ts.ModuleKind.NodeNext,
    strict: true,
    noEmit: true,
    skipLibCheck: true,
    types: ['node'],
    paths: { exceljs: [entry] },
  };
  const lines = ["import type * as API from 'exceljs';"];
  for (const [i, { owner, method, args }] of [...cases.values()].entries()) {
    lines.push(
      `declare const o${i}: API.${owner}; declare const a${i}: [${args.join(', ')}]; o${i}.${method}(...a${i});`,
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
  const failed = new Set();
  for (const diagnostic of program.getSemanticDiagnostics(source)) {
    const index = source.getLineAndCharacterOfPosition(diagnostic.start).line - 1;
    assert.ok(labels[index], ts.flattenDiagnosticMessageText(diagnostic.messageText, ' '));
    failed.add(labels[index]);
  }
  return [...failed];
}

export function primitiveCalls(ts, checker, properties, input, output) {
  const cases = samples(ts, checker, properties);
  assert.ok(cases.has('Worksheet.getCell(number | string, number | string)'));
  assert.ok(cases.has('Worksheet.getCell(string, undefined)'));
  assert.ok(cases.has('Range.decode(number, number, number, number)'));
  assert.deepEqual(check(ts, input, cases), [], 'Generated calls must compile against ExcelJS');
  return { count: cases.size, failed: check(ts, output, cases) };
}
