// Compares ExcelJS and ExcelTS on every .xlsx and .xlsm file under the given folders.
// Usage: node test/corpus.mjs <prefix with exceljs> <folder>...
// Run after npm run build. Files over 5 MB are skipped and listed.
import { spawn } from 'node:child_process';
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath, pathToFileURL } from 'node:url';

const script = fileURLToPath(import.meta.url);
const root = path.resolve(path.dirname(script), '..');
const maxBytes = 5 * 1024 * 1024;
const stallMs = 15_000;
const workerCount = 4;
// Files ExcelJS opens and ExcelTS rejects on purpose. A listed file that opens fails the run.
const expected = new Map([
  ['missing-bits.xlsx', 'the package has no workbook part, so ExcelJS returns an empty workbook'],
]);

// Internal worker mode: reads file names from stdin and prints one JSON line per file.
async function work(lib, prefix, op) {
  const X =
    lib === 'js'
      ? createRequire(path.join(prefix, 'package.json'))('exceljs')
      : await loadExcelTS();
  let input = '';
  for await (const chunk of process.stdin) input += chunk;
  for (const file of input.split('\n').filter(Boolean)) {
    process.stdout.write(
      `${JSON.stringify({ file, ...(await (op === 'stream' ? stream(X, file) : check(X, file, op === 'resave'))) })}\n`,
    );
  }
}

async function loadExcelTS() {
  const built = path.join(root, 'lib', 'index.js');
  if (!fs.existsSync(built)) throw new Error('Run npm run build before the corpus check');
  const module = await import(pathToFileURL(built).href);
  return module.Workbook ? module : module.default;
}

async function check(X, file, resave) {
  const book = new X.Workbook();
  try {
    await book.xlsx.readFile(file);
  } catch (error) {
    return { ok: false, stage: 'read', ...describe(error) };
  }
  if (!resave) return { ok: true };
  try {
    const buffer = await book.xlsx.writeBuffer();
    await new X.Workbook().xlsx.load(buffer);
    return { ok: true };
  } catch (error) {
    return { ok: false, stage: 'resave', ...describe(error) };
  }
}

async function stream(X, file) {
  const options = { styles: 'cache', hyperlinks: 'cache' };
  let rows = 0;
  try {
    for await (const sheet of new X.stream.xlsx.WorkbookReader(file, options))
      for await (const row of sheet) if (row.hasValues) rows++;
    return { ok: true, rows };
  } catch (error) {
    return { ok: false, stage: 'stream', ...describe(error) };
  }
}

// The first two library frames of the stack, skipping the shared budget helper.
function describe(error) {
  const message = String(error?.message ?? error)
    .split('\n')[0]
    .slice(0, 200);
  const frames = [];
  for (const line of String(error?.stack ?? '').split('\n')) {
    const match = line.match(/lib\/([^\s:()]+\.[cm]?js):\d+:\d+/);
    if (!match || match[1].endsWith('budget.js')) continue;
    const name = line.trim().match(/^at (?:async )?([^\s(]+) \(/)?.[1] ?? '<anonymous>';
    frames.push(`${name} ${match[1]}`);
    if (frames.length === 2) break;
  }
  return { message, site: frames.join(' < ') || '(no library frame)' };
}

// Runs one worker on a list. Returns its answers and the file it failed on, if any.
function runWorker(lib, prefix, op, list) {
  return new Promise((resolve) => {
    const child = spawn(process.execPath, [script, '--worker', lib, prefix, op], {
      stdio: ['pipe', 'pipe', 'inherit'],
    });
    const answers = [];
    let buffer = '';
    let stalled = false;
    const kill = () => {
      stalled = true;
      child.kill('SIGKILL');
    };
    let timer = setTimeout(kill, stallMs);
    child.stdout.on('data', (chunk) => {
      clearTimeout(timer);
      timer = setTimeout(kill, stallMs);
      buffer += chunk;
      for (let end = buffer.indexOf('\n'); end >= 0; end = buffer.indexOf('\n')) {
        answers.push(JSON.parse(buffer.slice(0, end)));
        buffer = buffer.slice(end + 1);
      }
    });
    child.stdin.on('error', () => {});
    child.on('close', (code, signal) => {
      clearTimeout(timer);
      const reason = stalled
        ? `STALLED: no result after ${stallMs / 1000} s`
        : `worker exited (${code ?? signal})`;
      const failed = answers.length < list.length ? { file: list[answers.length], reason } : null;
      resolve({ answers, failed });
    });
    child.stdin.end(list.join('\n'));
  });
}

// Checks files through workerCount workers. A stalled or crashed file is recorded as failed,
// and its worker is restarted on the files after it.
async function checkAll(lib, prefix, op, files) {
  const results = new Map();
  const shards = Array.from({ length: workerCount }, (_, i) =>
    files.filter((_, j) => j % workerCount === i),
  );
  await Promise.all(
    shards.map(async (shard) => {
      let rest = shard;
      while (rest.length) {
        const { answers, failed } = await runWorker(lib, prefix, op, rest);
        for (const answer of answers) results.set(answer.file, answer);
        if (!failed) break;
        results.set(failed.file, {
          file: failed.file,
          ok: false,
          stage: op,
          message: failed.reason,
          site: '',
        });
        rest = rest.slice(answers.length + 1);
      }
    }),
  );
  return results;
}

function collect(folders) {
  const files = [];
  const skipped = [];
  const walk = (dir) => {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const file = path.join(dir, entry.name);
      if (entry.isDirectory()) walk(file);
      else if (/\.xls[xm]$/i.test(entry.name)) {
        const { size } = fs.statSync(file);
        if (size > maxBytes) skipped.push({ file, size });
        else files.push(file);
      }
    }
  };
  folders.forEach((folder) => walk(path.resolve(folder)));
  return { files: [...new Set(files)].sort(), skipped };
}

function printGroups(title, entries) {
  console.log(`\n${title}: ${entries.length}`);
  const groups = new Map();
  for (const [file, record] of entries) {
    const key = `${record.stage === 'resave' ? 'resave: ' : ''}${record.message} | ${record.site}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(file);
  }
  for (const [key, list] of [...groups].sort((a, b) => b[1].length - a[1].length)) {
    console.log(`\n[${list.length}] ${key}`);
    for (const file of list) console.log(`  ${file}`);
  }
}

async function main() {
  const [prefixArg, ...folders] = process.argv.slice(2);
  if (!prefixArg || !folders.length)
    throw new Error('Usage: node test/corpus.mjs <prefix with exceljs> <folder>...');
  const prefix = path.resolve(prefixArg);
  const version = createRequire(path.join(prefix, 'package.json'))('exceljs/package.json').version;
  const { files, skipped } = collect(folders);
  if (skipped.length) {
    console.log(`skipped ${skipped.length} files over 5 MB:`);
    for (const { file, size } of skipped)
      console.log(`  ${file} (${(size / 1024 / 1024).toFixed(1)} MB)`);
  }
  console.log(`checking ${files.length} files with ExcelJS ${version} and ExcelTS`);

  const js = await checkAll('js', prefix, 'read', files);
  const ts = await checkAll('ts', '-', 'read', files);
  const rejected = files.filter((file) => js.get(file).ok && !ts.get(file).ok);
  const opened = files.filter((file) => ts.get(file).ok);
  const resaved = await checkAll('ts', '-', 'resave', opened);
  const resaveFailures = opened.filter((file) => !resaved.get(file).ok);
  const jsStreams = await checkAll('js', prefix, 'stream', files);
  const tsStreams = await checkAll('ts', '-', 'stream', files);
  const streamed = files.filter((file) => jsStreams.get(file).ok);
  const streamFailures = streamed.filter((file) => {
    const { ok, rows } = tsStreams.get(file);
    return !ok || rows < jsStreams.get(file).rows;
  });

  console.log(
    `ExcelJS opened ${files.filter((file) => js.get(file).ok).length}; ExcelTS opened ${opened.length}; ` +
      `ExcelTS rejected ${files.length - opened.length} (${rejected.length} that ExcelJS opens)`,
  );
  console.log(
    `Streaming: ExcelJS read ${streamed.length}; ExcelTS read ${files.filter((file) => tsStreams.get(file).ok).length}`,
  );
  const known = (file) => expected.has(path.basename(file));
  const unexpected = rejected.filter((file) => !known(file));
  const stale = opened.filter(known);
  for (const file of rejected.filter(known))
    console.log(`expected rejection: ${file}: ${expected.get(path.basename(file))}`);
  for (const file of stale) console.log(`stale expected rejection: ${file}`);
  printGroups(
    'ExcelJS opens, ExcelTS rejects',
    unexpected.map((file) => [file, ts.get(file)]),
  );
  printGroups(
    'ExcelTS opens, re-save or reload fails',
    resaveFailures.map((file) => [file, resaved.get(file)]),
  );
  printGroups(
    'ExcelJS streams, ExcelTS fails or yields fewer rows',
    streamFailures.filter((file) => !known(file)).map((file) => [file, tsStreams.get(file)]),
  );
  process.exitCode =
    unexpected.length ||
    stale.length ||
    resaveFailures.length ||
    streamFailures.some((file) => !known(file))
      ? 1
      : 0;
}

if (process.argv[2] === '--worker') {
  const [, , , lib, prefix, op] = process.argv;
  await work(lib, prefix, op);
} else {
  await main();
}
