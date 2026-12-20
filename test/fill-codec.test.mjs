import test from 'node:test';
import assert from 'node:assert/strict';
import { fillXml, readFill } from '../dist/xlsx/fill.js';
import { parseXml as parse } from '../dist/xlsx/reader/xml.js';
import { Budget } from '../dist/xlsx/reader/budget.js';
const parseXml = (source) => parse(new TextEncoder().encode(source), new Budget());

test('fill codecs preserve pattern colors', () => {
  const fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: { argb: 'FF112233' },
    bgColor: { argb: 'FF445566' },
  };
  const xml = fillXml(fill);
  assert.match(xml, /patternType="solid"/);
  assert.deepEqual(readFill(parseXml(xml)), fill);
});

test('gradient path writes equal opposing bounds and reads stops', () => {
  const fill = {
    type: 'gradient',
    gradient: 'path',
    center: { left: 0.2, top: 0.7 },
    stops: [
      { position: 0, color: { argb: 'FF000000' } },
      { position: 1, color: { argb: 'FFFFFFFF' } },
    ],
  };
  const xml = fillXml(fill);
  assert.match(xml, /left="0.2" right="0.2" top="0.7" bottom="0.7"/);
  assert.deepEqual(readFill(parseXml(xml)), fill);
});

test('angle gradient writes degree and stops', () => {
  const fill = {
    type: 'gradient',
    gradient: 'angle',
    degree: 45,
    stops: [
      { position: 0, color: { argb: 'FF000000' } },
      { position: 1, color: { argb: 'FFFFFFFF' } },
    ],
  };
  assert.deepEqual(readFill(parseXml(fillXml(fill))), fill);
});

test('path gradients use OOXML zero defaults and preserve unequal edges', () => {
  const fill = {
    type: 'gradient',
    gradient: 'path',
    center: { left: 0.2, top: 0.6, right: 0, bottom: 0.4 },
    stops: [
      { position: 0, color: { argb: 'FF112233' } },
      { position: 1, color: { argb: 'FF445566' } },
    ],
  };
  const xml = fillXml(fill);
  assert.deepEqual(readFill(parseXml(xml)), fill);
  const omitted = (attrs) =>
    readFill(
      parseXml(xml.replace(/<gradientFill [^>]+>/, '<gradientFill type="path" ' + attrs + '>')),
    ).center;
  assert.deepEqual(omitted(''), { left: 0, top: 0 });
  assert.deepEqual(omitted('left="0.2" top="0.6"'), { left: 0.2, top: 0.6, right: 0, bottom: 0 });
  assert.deepEqual(omitted('right="0.2" bottom="0.6"'), {
    left: 0,
    top: 0,
    right: 0.2,
    bottom: 0.6,
  });
  assert.deepEqual(omitted('left="0.20" right="0.2"'), { left: 0.2, top: 0 });
});
