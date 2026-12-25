import assert from 'node:assert/strict';
import test from 'node:test';
import { readStyles, documentStyles, isDateFormat } from '../lib/xlsx/reader/styles.js';

const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const node = (name, attrs = {}, children = [], text = '') => ({
  name,
  uri: ns,
  attrs,
  children,
  text,
});
const empty = (name) => node(name);

function fixture() {
  return node('styleSheet', {}, [
    node('numFmts', {}, [node('numFmt', { numFmtId: '164', formatCode: 'yyyy-mm-dd hh:mm' })]),
    node('fonts', {}, [
      node('font'),
      node('font', {}, [
        node('b'),
        node('sz', { val: '12' }),
        node('name', { val: 'Arial' }),
        node('color', { rgb: 'FF123456' }),
      ]),
    ]),
    node('fills', {}, [
      node('fill', {}, [node('patternFill', { patternType: 'none' })]),
      node('fill', {}, [
        node('patternFill', { patternType: 'solid' }, [node('fgColor', { rgb: 'FFFF0000' })]),
      ]),
    ]),
    node('cellXfs', {}, [
      node('xf'),
      node('xf', { numFmtId: '14' }),
      node('xf', { numFmtId: '164', fontId: '1', fillId: '1' }, [
        node('alignment', { horizontal: 'center', vertical: 'center', wrapText: '1' }),
      ]),
    ]),
  ]);
}

test('reads builtin/custom number formats and supported style fields', () => {
  const styles = readStyles(fixture());
  assert.equal(styles[1].numFmt, 'mm-dd-yy');
  assert.equal(styles[2].numFmt, 'yyyy-mm-dd hh:mm');
  assert.deepEqual(styles[2].font, {
    name: 'Arial',
    size: 12,
    bold: true,
    color: { argb: 'FF123456' },
  });
  assert.deepEqual(styles[2].fill, {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FFFF0000' },
  });
  assert.deepEqual(styles[2].alignment, {
    horizontal: 'center',
    vertical: 'middle',
    wrapText: true,
  });
  assert.ok(Object.isFrozen(styles[2]));
});

test('identifies dates and ignores dangling component references', () => {
  assert.equal(isDateFormat('mm-dd-yy'), true);
  assert.equal(isDateFormat('0.00%'), false);
  const bad = fixture();
  bad.children.find((item) => item.name === 'cellXfs').children[1].attrs.fontId = '9';
  assert.equal(readStyles(bad)[1].font, undefined);
  assert.equal(readStyles(bad).length, readStyles(fixture()).length);
});

test('component sharing follows indexes rather than equal contents across formats', () => {
  const root = fixture();
  const fonts = root.children.find((entry) => entry.name === 'fonts').children;
  fonts.push(structuredClone(fonts[1]));
  const records = root.children.find((entry) => entry.name === 'cellXfs').children;
  records.push(node('xf', { fontId: '2', fillId: '1' }));
  const views = documentStyles(root);
  const a = views[2].view,
    b = views[3].view;
  assert.deepEqual(a.font, b.font);
  assert.notEqual(a.font, b.font);
  assert.equal(a.fill, b.fill);
  a.font.bold = false;
  assert.equal(b.font.bold, true);
});
