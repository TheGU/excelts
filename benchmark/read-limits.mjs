// Files with many records of one kind must load within the default limits, in
// time that grows with the number of records and not with its square.
import assert from 'node:assert/strict';
import { strToU8, unzipSync, zipSync } from 'fflate';
import { Workbook } from '@thegu/excelts';

const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const packageRels = 'http://schemas.openxmlformats.org/package/2006/relationships';
const list = (count, item) => {
  const parts = [];
  for (let i = 1; i <= count; i++) parts.push(item(i));
  return parts.join('');
};
const sheet = (rows, after = '') => ({
  'xl/worksheets/sheet1.xml': `<worksheet xmlns="${main}" xmlns:r="${rels}"><sheetData>${rows}</sheetData>${after}</worksheet>`,
});
const sheetRels = (items) => ({
  'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${packageRels}">${items}</Relationships>`,
});
const names = (items) => ({
  'xl/workbook.xml': `<workbook xmlns="${main}" xmlns:r="${rels}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames>${items}</definedNames></workbook>`,
});

// The smaller count, the parts of the file and a check that the last record arrived.
const kinds = {
  merges: [
    100_000,
    (n) => {
      const merges = list(n, (i) => `<mergeCell ref="A${i}:B${i}"/>`);
      return sheet('', `<mergeCells>${merges}</mergeCells>`);
    },
    (tab, n) => assert.equal(tab.getCell('B' + n).master.address, 'A' + n),
  ],
  validations: [
    100_000,
    (n) => {
      const rule = (i) =>
        `<dataValidation type="whole" sqref="A${i}:B${i}"><formula1>1</formula1></dataValidation>`;
      return sheet('', `<dataValidations>${list(n, rule)}</dataValidations>`);
    },
    (tab, n) => assert.equal(tab.dataValidations.find('B' + n).type, 'whole'),
  ],
  conditions: [
    20_000,
    (n) => {
      const rule = (i) =>
        `<conditionalFormatting sqref="A${i}"><cfRule type="expression" priority="${i}"><formula>A${i}&gt;1</formula></cfRule></conditionalFormatting>`;
      return sheet('', list(n, rule));
    },
    (tab, n) => assert.equal(tab.conditionalFormattings.length, n),
  ],
  hyperlinks: [
    50_000,
    (n) => {
      const rows = list(n, (i) => `<row r="${i}"><c r="A${i}"><v>${i}</v></c></row>`);
      const links = list(n, (i) => `<hyperlink ref="A${i}" r:id="rId${i}"/>`);
      const target = (i) =>
        `<Relationship Id="rId${i}" Type="${rels}/hyperlink" Target="https://example.org/${i}" TargetMode="External"/>`;
      return { ...sheet(rows, `<hyperlinks>${links}</hyperlinks>`), ...sheetRels(list(n, target)) };
    },
    (tab, n) => assert.equal(tab.getCell('A' + n).hyperlink, 'https://example.org/' + n),
  ],
  names: [
    20_000,
    (n) => names(list(n, (i) => `<definedName name="Name_${i}">S!$A$${i}</definedName>`)),
    (tab, n) => assert.equal(tab.workbook.definedNames.model.length, n),
  ],
  areas: [
    20_000,
    (n) => {
      const ranges = list(n, (i) => (i > 1 ? ',' : '') + `S!$A$${i * 2}`);
      return names(`<definedName name="All">${ranges}</definedName>`);
    },
    (tab, n) => assert.equal(tab.workbook.definedNames.model[0].ranges.length, n),
  ],
  tables: [
    1000,
    (n) => {
      const parts = list(n, (i) => `<tablePart r:id="rId${i}"/>`);
      const target = (i) =>
        `<Relationship Id="rId${i}" Type="${rels}/table" Target="../tables/table${i}.xml"/>`;
      const files = {
        ...sheet('', `<tableParts>${parts}</tableParts>`),
        ...sheetRels(list(n, target)),
      };
      for (let i = 1; i <= n; i++)
        files[`xl/tables/table${i}.xml`] =
          `<table xmlns="${main}" id="${i}" name="T_${i}" displayName="T_${i}" ref="A${i * 3}:A${i * 3 + 1}"><tableColumns count="1"><tableColumn id="1" name="H"/></tableColumns></table>`;
      return files;
    },
    (tab, n) => assert.equal(tab.getTables().length, n),
  ],
  formats: [
    15_000,
    (n) => {
      const xf = (i) =>
        `<xf numFmtId="${i % 2 ? 14 : 10}" applyAlignment="1"><alignment indent="${i % 250}"/></xf>`;
      const rows = list(n, (i) => `<row r="${i}"><c r="A${i}" s="${i}"><v>${i}</v></c></row>`);
      return {
        ...sheet(rows),
        'xl/styles.xml': `<styleSheet xmlns="${main}"><fonts><font/></fonts><fills><fill/></fills><borders><border/></borders><cellXfs><xf/>${list(n, xf)}</cellXfs></styleSheet>`,
      };
    },
    (tab, n) => assert.equal(tab.getCell('A' + n).alignment.indent, n % 250),
  ],
};

const book = new Workbook();
book.addWorksheet('S').getCell('A1').value = 1;
const base = unzipSync(await book.xlsx.writeBuffer());

async function measure(count, build, check) {
  const files = Object.entries(build(count)).map(([path, xml]) => [path, strToU8(xml)]);
  const bytes = zipSync({ ...base, ...Object.fromEntries(files) }, { level: 1 });
  const start = performance.now();
  const copy = await new Workbook().xlsx.load(bytes);
  const elapsed = performance.now() - start;
  check(copy.worksheets[0], count);
  return elapsed;
}

// Compile the reader before the first measurement.
for (const [count, build, check] of Object.values(kinds)) await measure(count / 20, build, check);
for (const [name, [count, build, check]] of Object.entries(kinds)) {
  const small = await measure(count, build, check);
  const large = await measure(count * 4, build, check);
  console.log(
    `${name}: ${count} in ${Math.round(small)} ms, ${count * 4} in ${Math.round(large)} ms`,
  );
  // Comparing each record with all others takes 16 times as long.
  assert.ok(large < small * 9, `${name} grew ${(large / small).toFixed(1)} times`);
}
console.log(`${process.version} peak RSS ${Math.round(process.resourceUsage().maxRSS / 1024)} MiB`);
