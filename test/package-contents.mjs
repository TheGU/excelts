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
// npm writes the archive of @scope/name as scope-name.
const archive = meta.name.replace(/^@/, '').replace('/', '-');
assert.equal(pkg.filename, archive + '-' + meta.version + '.tgz');
assert.equal(pkg.name, meta.name);
assert.equal(pkg.version, meta.version);
// The README promises three runtime packages, with no transitive installs.
const runtime = ['@zip.js/zip.js', 'fflate', 'sax'];
assert.deepEqual(Object.keys(meta.dependencies).sort(), runtime);
const lock = JSON.parse(readFileSync('package-lock.json', 'utf8'));
const installed = Object.entries(lock.packages)
  .filter(([path, entry]) => path && !entry.dev)
  .map(([path]) => path)
  .sort();
assert.deepEqual(
  installed,
  runtime.map((name) => 'node_modules/' + name),
);
// TypeScript with moduleResolution node10 does not read exports.
assert.equal(meta.types, meta.exports['.'].types);
assert.equal(meta.main, meta.exports['.'].default);
const bundles = ['dist/excelts.js', 'dist/excelts.min.js'];
const aliases = ['dist/excelts.bare.js', 'dist/excelts.bare.min.js'];
const expected = new Set([
  'package.json',
  'LICENSE',
  'README.md',
  'dist/package.json',
  'dist/excelts.d.cts',
  'dist/excelts.cjs',
  ...bundles,
  ...aliases,
]);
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
        expected.add('lib/' + name.slice(0, -3) + suffix);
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
      '\nMove old lib and dist output aside and rebuild from source.',
  );
}
// The installed README can only resolve relative links to packaged files.
const packagedFiles = new Set(pkg.files.map((file) => file.path));
for (const [, target] of readFileSync('README.md', 'utf8').matchAll(/\]\(([^)\s]+)\)/g)) {
  if (target.startsWith('#') || /^[a-z][a-z0-9+.-]*:/i.test(target)) continue;
  const path = target.split('#')[0].replace(/^\.\//, '');
  assert.ok(packagedFiles.has(path), 'README link outside package: ' + target);
}
for (const [i, path] of aliases.entries()) {
  assert.ok(
    readFileSync(path).equals(readFileSync(bundles[i])),
    path + ' must match ' + bundles[i],
  );
}
const [readable, minified] = bundles.map((path) => readFileSync(path, 'utf8'));
assert.ok(minified.length < readable.length, 'Expected a smaller minified script');
// Each platform keeps its own adapter.
for (const file of expected.size ? [] : pkg.files) {
  if (file.path.startsWith('lib/platform/browser') || !/^lib\/.*\.js$/.test(file.path)) continue;
  assert.doesNotMatch(readFileSync(file.path, 'utf8'), /from '[./]*(platform\/)?browser[-.]/);
}
// XML parser types are internal and must stay out of the public declarations.
for (const { path } of pkg.files)
  if (path.endsWith('.d.ts'))
    assert.doesNotMatch(
      readFileSync(path, 'utf8'),
      /['"]sax['"]/,
      'Internal sax import in ' + path,
    );
for (const script of [readable, minified]) {
  assert.doesNotMatch(script, /["']node:/, 'Node modules in a browser script');
  for (const path of [
    'LICENSE',
    'node_modules/fflate/LICENSE',
    'node_modules/sax/LICENSE.md',
    'node_modules/@zip.js/zip.js/LICENSE',
    'node_modules/esbuild/LICENSE.md',
  ]) {
    const license = readFileSync(path, 'utf8').trim().replaceAll('\r\n', '\n');
    assert.ok(script.includes(license), 'Missing license from ' + path);
  }
}
console.error('Verified', pkg.files.length, 'package files,', pkg.size, 'compressed bytes');
if (manifest) console.log(pkg.filename);
