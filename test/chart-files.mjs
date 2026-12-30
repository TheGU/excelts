// Builds the charts of workbooks that Excel wrote again with addChart and compares the parts.
//
// Usage: node test/chart-files.mjs <folder with the chart_*.xlsx files of XlsxWriter>
// Run from the repository root after npm run build.
import assert from 'node:assert/strict';
import { readdir, readFile } from 'node:fs/promises';
import { join } from 'node:path';
import { strFromU8, unzipSync } from 'fflate';
import sax from 'sax';
import { Workbook } from '@thegu/excelts';

const [folder] = process.argv.slice(2);
if (!folder) throw new Error('Name the folder of the workbooks');

/** One line for each element, with its path, attributes and text. */
function lines(xml) {
  const result = [];
  const path = [];
  const parser = sax.parser(true);
  parser.onopentag = ({ name, attributes }) => {
    path.push(name);
    const own = Object.entries(attributes).filter(([key]) => !key.startsWith('xmlns'));
    result.push([path.join('/').replace('c:chartSpace/', ''), JSON.stringify(own)]);
  };
  parser.ontext = (text) => result.at(-1)?.push(text);
  parser.onclosetag = () => path.pop();
  parser.write(xml).close();
  return result.map((line) => line.join(' '));
}
/** The files are from Excel 2007. These elements have other defaults elsewhere, so ExcelTS writes them. */
const stated =
  /\/c:(roundedCorners|varyColors|overlay|delete|majorTickMark|minorTickMark|noMultiLvlLbl|invertIfNegative|smooth|show(LegendKey|Val|CatName|SerName|Percent|BubbleSize|LeaderLines)) \[\["val","(0|out|none)"\]\]$|(autoTitleDeleted|dispBlanksAs) /;
/** What Excel adds to its own files, and label positions, which have no setting here. */
const left =
  /c:(lang|layout|printSettings|headerFooter|pageMargins|pageSetup|dLblPos)( |$)|legend\/c:txPr|catAx\/c:numFmt /;
const chartLines = (xml) =>
  lines(
    xml.replace(/<c:axId val="\d+"\/>|<c:crossAx val="\d+"\/>/g, (tag) => tag.replace(/\d+/, 'n')),
  )
    .map((line) => line.replace(/^(\/)?c:/, '/c:'))
    .filter((line) => !stated.test(line) && !left.test(line))
    // The order of attributes and of runs says nothing here.
    .map((line) => line.replace(/ \[\]$/, ''));

const load = async (name) => new Workbook().xlsx.load(await readFile(join(folder, name)));
const part = async (book, number) =>
  strFromU8(unzipSync(await book.xlsx.writeBuffer())[`xl/charts/chart${number}.xml`]);

/** What the file has beyond the settings that a loaded chart reports. */
const files = {
  chart_column01: {},
  chart_column02: {},
  chart_column03: {},
  chart_bar01: {},
  chart_bar02: {},
  chart_bar03: {},
  chart_line01: {},
  chart_area01: {},
  chart_area02: {},
  chart_area03: {},
  chart_pie01: {},
  chart_doughnut01: {},
  chart_scatter01: {},
  chart_scatter02: { lines: true },
  chart_scatter03: { lines: true, markers: false },
  chart_title02: {},
  chart_axis04: {},
  chart_axis08: { axes: { category: { reverse: true } } },
  chart_name02: {},
  chart_data_labels07: { dataLabels: { value: true } },
  chart_data_labels11: { dataLabels: { value: true } },
  chart_data_labels15: { dataLabels: { value: true } },
  chart_blank04: {},
  chart_str01: {},
};
let failed = 0;
for (const [name, extra] of Object.entries(files)) {
  const file = name + '.xlsx';
  const original = strFromU8(unzipSync(await readFile(join(folder, file)))['xl/charts/chart1.xml']);
  const book = await load(file);
  for (const sheet of book.worksheets) {
    const [chart, ...others] = sheet.getCharts();
    if (!chart) continue;
    for (const item of [chart, ...others]) sheet.removeChart(item);
    sheet.addChart({ ...chart.options, ...extra }, chart.range);
    break;
  }
  const expected = chartLines(original);
  const actual = chartLines(await part(book, 1));
  try {
    assert.deepEqual(actual, expected);
    console.log(name, 'same');
  } catch {
    failed++;
    console.log(name, 'DIFFERENT');
    for (const line of expected.filter((line) => !actual.includes(line)))
      console.log('  Excel  ', line);
    for (const line of actual.filter((line) => !expected.includes(line)))
      console.log('  ExcelTS', line);
  }
}

/** The cached points below each formula of a part. */
function caches(xml) {
  const found = new Map();
  for (const [, kind, formula, cache] of xml.matchAll(
    /<c:(num|str)Ref><c:f>([^<]*)<\/c:f>(.*?)<\/c:\1Ref>/gs,
  ))
    // The date format of the system. The files come from a British one.
    found.set(kind + ' ' + formula, cache.replace('>dd/mm/yyyy<', '>m/d/yyyy<'));
  return found;
}
let listed = 0;
let compared = 0;
const types = {};
const skipped = [];
for (const file of (await readdir(folder)).filter((name) => /^chart_.*\.xlsx$/.test(name))) {
  const untouched = await load(file);
  const book = await load(file);
  const added = [];
  for (const sheet of book.worksheets)
    for (const chart of sheet.getCharts()) {
      listed++;
      types[chart.type] = (types[chart.type] ?? 0) + 1;
      added.push([sheet.name, chart]);
    }
  assert.deepEqual(await book.xlsx.writeBuffer(), await untouched.xlsx.writeBuffer(), file);
  // Compare the values that Excel stored with those that a new chart gets from the cells.
  for (const [sheet, { type, options, range }] of added) {
    const from = new Workbook();
    from.model = book.model;
    const target = from.getWorksheet(sheet);
    const before = unzipSync(await from.xlsx.writeBuffer());
    const known = new Map(
      Object.entries(before)
        .filter(([name]) => /charts\/chart\d+\.xml$/.test(name))
        .flatMap(([, bytes]) => [...caches(strFromU8(bytes))]),
    );
    for (const chart of target.getCharts()) target.removeChart(chart);
    try {
      const { title, series, axes } = options;
      target.addChart(
        {
          type: type === 'pie' ? 'doughnut' : type === 'other' ? 'line' : type,
          title,
          series,
          ...(type !== 'pie' && type !== 'doughnut' && { axes }),
        },
        range,
      );
    } catch (error) {
      skipped.push(`${file}: ${error.message}`);
      continue;
    }
    for (const [formula, cache] of caches(await part(from, 1))) {
      if (!known.has(formula)) continue;
      compared++;
      const expected = known.get(formula);
      if (cache === expected) continue;
      failed++;
      console.log(`${file} ${formula}\n  Excel   ${expected}\n  ExcelTS ${cache}`);
    }
  }
}
console.log(`${listed} charts listed`, types);
console.log(`${compared} caches compared`);
console.log('Not built again:\n  ' + skipped.join('\n  '));
console.log(failed ? `${failed} differences` : 'No differences');
process.exitCode = failed ? 1 : 0;
