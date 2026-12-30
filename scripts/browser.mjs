// Build classic scripts and a CommonJS file from the same public entry point as ESM consumers.
import { copyFileSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { build } from 'esbuild';

// Keep notices with the scripts even when copied out of the npm package.
const licenses = [
  ['ExcelTS', 'LICENSE'],
  ['@zip.js/zip.js', 'node_modules/@zip.js/zip.js/LICENSE'],
  ['fflate', 'node_modules/fflate/LICENSE'],
  ['sax', 'node_modules/sax/LICENSE.md'],
  ['esbuild', 'node_modules/esbuild/LICENSE.md'],
].map(([name, path]) => {
  const text = readFileSync(path, 'utf8').trim().replaceAll('\r\n', '\n');
  if (text.includes('*/')) throw new Error('Review license comment in ' + path);
  return name + '\n' + text;
});
const notices = '/*!\n' + licenses.join('\n\n') + '\n*/';

// Keep the public .js filenames usable by both script tags and Node require.
// The library and its declarations live in the root ESM package scope.
mkdirSync('dist', { recursive: true });
writeFileSync('dist/package.json', '{"type":"commonjs"}\n');
copyFileSync('scripts/browser.d.cts', 'dist/excelts.d.cts');

const wrapper = `(function (factory) {
  if (typeof module === "object" && module && module.exports) {
    module.exports = factory();
  } else if (typeof define === "function" && define.amd) {
    define([], factory);
  } else {
    globalThis.ExcelTS = factory();
  }
})(function () {`;

for (const minify of [false, true]) {
  const suffix = minify ? '.min.js' : '.js';
  const outfile = 'dist/excelts' + suffix;
  await build({
    entryPoints: ['lib/index.js'],
    outfile,
    platform: 'browser',
    target: 'es2022',
    bundle: true,
    format: 'iife',
    globalName: 'ExcelTS',
    minify,
    legalComments: 'eof',
    banner: { js: wrapper },
    footer: { js: 'return ExcelTS;\n});\n' + notices },
  });
  // Static script tags need actual files. Both standard bundles already
  // run without polyfills, so the bare names reuse the exact same bytes.
  copyFileSync(outfile, 'dist/excelts.bare' + suffix);
}

// Jest cannot require an ES module. Node itself never selects this file, so
// import and require share one implementation there.
await build({
  entryPoints: ['lib/index.js'],
  outfile: 'dist/excelts.cjs',
  platform: 'node',
  target: 'node22',
  bundle: true,
  format: 'cjs',
  legalComments: 'eof',
  footer: { js: notices },
});
