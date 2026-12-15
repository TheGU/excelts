import test from 'node:test';
import assert from 'node:assert/strict';
import { timeFormula } from '../dist/xlsx/time-period.js';

const expected = {
  today: 'FLOOR(B2,1)=TODAY()',
  yesterday: 'FLOOR(B2,1)=TODAY()-1',
  tomorrow: 'FLOOR(B2,1)=TODAY()+1',
  last7Days: 'AND(TODAY()-FLOOR(B2,1)<=6,FLOOR(B2,1)<=TODAY())',
  thisWeek:
    'AND(TODAY()-ROUNDDOWN(B2,0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(B2,0)-TODAY()<=7-WEEKDAY(TODAY()))',
  lastWeek:
    'AND(TODAY()-ROUNDDOWN(B2,0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(B2,0)<(WEEKDAY(TODAY())+7))',
  nextWeek:
    'AND(ROUNDDOWN(B2,0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(B2,0)-TODAY()<(15-WEEKDAY(TODAY())))',
  thisMonth: 'AND(MONTH(B2)=MONTH(TODAY()),YEAR(B2)=YEAR(TODAY()))',
  lastMonth: 'AND(MONTH(B2)=MONTH(EDATE(TODAY(),0-1)),YEAR(B2)=YEAR(EDATE(TODAY(),0-1)))',
  nextMonth: 'AND(MONTH(B2)=MONTH(EDATE(TODAY(),0+1)),YEAR(B2)=YEAR(EDATE(TODAY(),0+1)))',
};
test('time period formulas match ExcelJS 4.4.0', () => {
  for (const [period, formula] of Object.entries(expected))
    assert.equal(timeFormula(period, 'B2'), formula, period);
});
test('time period formula substitutes anchor and rejects unknown periods', () => {
  assert.equal(timeFormula('today', 'C7'), 'FLOOR(C7,1)=TODAY()');
  assert.throws(() => timeFormula('invalid', 'B2'), RangeError);
});
