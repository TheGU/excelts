// Verify npm's manifest for either a real tarball or a dry run. Running tsc
// does not remove compiler output for deleted or renamed modules.
import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import assert from 'node:assert/strict';

const manifest = process.argv[2];
const raw = readFileSync(manifest ?? 0, 'utf8');
const packages = JSON.parse(raw);
assert.ok(
  Array.isArray(packages) && packages.length === 1,
  'Expected an npm pack manifest for one package',
);
const [pkg] = packages;
const meta = JSON.parse(readFileSync('package.json', 'utf8'));
assert.equal(pkg.filename, meta.name + '-' + meta.version + '.tgz');
assert.equal(pkg.name, meta.name);
assert.equal(pkg.version, meta.version);
const expected = new Set(['package.json', 'LICENSE', 'README.md']);
function sources(directory = 'src', prefix = '') {
  for (const entry of readdirSync(directory, { withFileTypes: true })) {
    const name = prefix + entry.name;
    if (entry.isDirectory()) sources(join(directory, entry.name), name + '/');
    else {
      assert.ok(
        entry.isFile() && name.endsWith('.ts') && !name.endsWith('.d.ts'),
        'Unexpected source ' + name,
      );
      expected.add('src/' + name);
      for (const suffix of ['.js', '.js.map', '.d.ts', '.d.ts.map'])
        expected.add('dist/' + name.slice(0, -3) + suffix);
    }
  }
}
sources();
const unexpected = [];
for (const file of pkg.files) {
  if (!expected.delete(file.path)) unexpected.push(file.path);
}
if (unexpected.length || expected.size) {
  throw new Error(
    'Unexpected package files ' +
      JSON.stringify(unexpected) +
      '\nMissing package files ' +
      JSON.stringify([...expected]) +
      '\nMove old dist output aside and rebuild from source.',
  );
}
console.error('Verified', pkg.files.length, 'package files,', pkg.size, 'compressed bytes');
if (manifest) console.log(pkg.filename);
