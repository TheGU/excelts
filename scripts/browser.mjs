// Build classic scripts from the same public entry point as ESM consumers.
import { copyFileSync, readFileSync } from 'node:fs';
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

for (const minify of [false, true]) {
  const suffix = minify ? '.min.js' : '.js';
  const outfile = 'dist/excelts' + suffix;
  await build({
    entryPoints: ['dist/index.js'],
    outfile,
    platform: 'browser',
    target: 'es2022',
    bundle: true,
    format: 'iife',
    globalName: 'ExcelTS',
    minify,
    legalComments: 'eof',
    footer: { js: '/*!\n' + licenses.join('\n\n') + '\n*/' },
  });
  // Static script tags need actual files. Both standard bundles already
  // run without polyfills, so the bare names reuse the exact same bytes.
  copyFileSync(outfile, 'dist/excelts.bare' + suffix);
}
