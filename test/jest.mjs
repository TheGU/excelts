// Run an installed package in real Jest. Prepare a folder outside the project:
//
//   npm init -y
//   npm install <archive> jest jest-environment-jsdom ts-jest typescript@5.9.3 @types/jest @types/node
//   node test/jest.mjs <folder>
import { spawnSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { join, resolve } from 'node:path';

const folder = resolve(process.argv[2]);
const require = createRequire(join(folder, 'index.js'));
const project = mkdtempSync(join(folder, 'jest-'));

const body = `
test('files, passwords and streams', async () => {
  const folder = mkdtempSync(join(tmpdir(), 'jest-'));
  try {
    const file = join(folder, 'book.xlsx');
    const book = new Workbook();
    book.addWorksheet('Items').addRow(['Tea', new Date(Date.UTC(2026, 0, 2))]);
    await book.xlsx.writeFile(file, { password: 'secret' });
    const copy = await new Workbook().xlsx.readFile(file, { password: 'secret' });
    expect(copy.getWorksheet('Items')!.getCell('A1').value).toBe('Tea');
    expect(copy.getWorksheet('Items')!.getCell('B1').value).toBeInstanceOf(Date);
    const writer = new stream.xlsx.WorkbookWriter({ filename: file });
    writer.addWorksheet('Rows').addRow([5]).commit();
    await writer.commit();
    const values: unknown[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(file, {}))
      for await (const row of sheet) values.push(row.getCell(1).value);
    expect(values).toEqual([5]);
  } finally {
    rmSync(folder, { recursive: true, force: true });
  }
});
`;
const names = {
  '@thegu/excelts': '{ Workbook, stream }',
  'node:fs': '{ mkdtempSync, rmSync }',
  'node:os': '{ tmpdir }',
  'node:path': '{ join }',
};
const files = {
  'typescript.test.ts':
    Object.entries(names)
      .map(([path, list]) => `import ${list} from '${path}';\n`)
      .join('') + body,
  'javascript.test.js':
    Object.entries(names)
      .map(([path, list]) => `const ${list} = require('${path}');\n`)
      .join('') + body.replace(/!\.|: unknown\[\]/g, (text) => (text === '!.' ? '.' : '')),
  'page.test.js': `/** @jest-environment ./environment.js */
test('a page', async () => {
  expect(document.body).toBeDefined();
  const { Workbook } = require('@thegu/excelts/dist/es5');
  const book = new Workbook();
  book.addWorksheet('Items').addRow(['Tea', 3]);
  const copy = await new Workbook().xlsx.load(await book.xlsx.writeBuffer());
  expect(copy.getWorksheet('Items').getCell('B1').value).toBe(3);
});
`,
  // The environment of the guide.
  'environment.js': readFileSync(new URL('../docs/GUIDE.md', import.meta.url), 'utf8').match(
    /```js\n(const \{ TestEnvironment \}.*?)```/s,
  )[1],
  'package.json': JSON.stringify({
    jest: { transform: { '\\.ts$': 'ts-jest' } },
  }),
  'tsconfig.json': JSON.stringify({
    compilerOptions: {
      module: 'commonjs',
      target: 'es2022',
      esModuleInterop: true,
      strict: true,
      skipLibCheck: true,
      types: ['node', 'jest'],
    },
  }),
};
try {
  for (const [name, text] of Object.entries(files)) writeFileSync(join(project, name), text);
  const { status } = spawnSync(
    process.execPath,
    [join(require.resolve('jest/package.json'), '../bin/jest.js'), '--ci'],
    { cwd: project, stdio: 'inherit' },
  );
  if (status) throw new Error('Jest failed');
  console.log('Passed in Jest', require('jest/package.json').version, 'on Node', process.version);
} finally {
  rmSync(project, { recursive: true, force: true });
}
