// The sums that the steps of a refused insert show with the new row in them (`insert-sums.ts`): `+`,
// `*` and `/` (ECMA-376 Part 1, 18.17.2.2) and `SUM` (18.17.7.306).

import { describe, expect, test } from 'bun:test';
import { partSum, sumFromHeader, withRow } from '../insert-sums.ts';

const sum = (text: string, host = 'Bank') => partSum(text, host, 'Bank');
/** The text with the row `r` in it. */
const added = (text: string, r: number, host = 'Bank') => withRow(text, host, 'Bank', r - 1);

describe('withRow', () => {
  test.each([
    ['F3+SUM(F4:F6)', 2, 'F2+F3+SUM(F4:F6)'],
    ['F2+SUM(F4:F6)', 3, 'F2+SUM(F3:F6)'],
    ['SUM(F2:F4)+F6', 5, 'SUM(F2:F5)+F6'],
    ['F3+F4+F5', 2, 'F2+F3+F4+F5'],
    ['SUM(F3,F4:F6)', 2, 'SUM(F2,F3,F4:F6)'],
    ['SUM(F3:F4)+SUM(F6:F8)', 5, 'SUM(F3:F4)+SUM(F5:F8)'],
    ['SUM(F4:F6)*2', 2, 'SUM(F2,F4:F6)*2'],
    ['F3*2+SUM(F4:F6)*2', 2, 'F2*2+F3*2+SUM(F4:F6)*2'],
    ['2*F3+2*F4', 5, '2*F3+2*F4+2*F5'],
    ['(F3+F4)*2', 2, '(F2+F3+F4)*2'],
    ['SUM((F3),F4)', 2, 'SUM((F2+F3),F4)'],
    ['SUM(F3+F4,F5)', 6, 'SUM(F3+F4,F5,F6)'],
    ['F4+F3', 2, 'F4+F2+F3'],
    ['F3/2+F4/2', 2, 'F2/2+F3/2+F4/2'],
    ['F3*$H$1+F4*$H$1', 2, 'F2*$H$1+F3*$H$1+F4*$H$1'],
    ['$F$3*2+$F$4*2', 2, '$F$2*2+$F$3*2+$F$4*2'],
    ["'Bank'!F3+SUM(Bank!F4:F6)", 2, "'Bank'!F2+'Bank'!F3+SUM(Bank!F4:F6)"],
  ])('%s with row %d', (text, r, full) => expect(added(text, r)).toBe(full));

  test('gives nothing when the row is in the sum, or the text is too long', () => {
    expect(added('F2+SUM(F3:F5)', 4)).toBeUndefined();
    expect(added('F2', 3)).toBeUndefined();
    const long = [...Array(15).keys()].map((k) => `F${k + 10}`).join('+');
    expect(added(long, 9)).toBeUndefined();
  });
});

test('partSum reads no text that leaves a doubt', () => {
  for (const text of [
    'F2*2+F3*3', // two factors
    'F2-F3',
    'F2+G3',
    'F2+F2', // one amount twice
    'F2+SUM(F2:F5)',
    'F2*F3',
    '2/F2',
    'F2*0',
    'F2^2',
    'F2*50%',
    'F2*H1', // a copy of the formula would read another rate
    'F2*$F$9', // the rate is in the column of the amounts
    '$F$2*$H$1', // each one can be the rate
    'F2+5',
    'F2+F3:F5', // a range in an operation is no sum
    'SUM(F2:F3*2)',
    'SUM(F2:G3)',
    'SUM(F:F)',
    'ROUND(F2+F3,2)',
    'F2+Rate',
    'F2+Report!F3',
    'F2+[1]Bank!F3',
    'F2+',
    'SUM()',
    '',
  ])
    expect([text, sum(text)]).toEqual([text, undefined]);
  expect(sum('F2+F3', 'Report')).toBeUndefined();
});

test('sumFromHeader gives one range for the whole list only', () => {
  const whole = (text: string, host = 'Bank') => {
    const own = sum(text, host);
    return own && sumFromHeader(own, [0, 4]);
  };
  expect(whole('F2+SUM(F3:F5)')).toBe('SUM(F$1:F5)');
  expect(whole('F2*2+SUM(F3:F5)*2')).toBe('SUM(F$1:F5)*2');
  expect(whole('F2/4+SUM(F3:F5)/4')).toBe('SUM(F$1:F5)/4');
  expect(whole('Bank!F2+SUM(Bank!F3:F5)', 'Report')).toBe('SUM(Bank!F$1:F5)');
  for (const text of ['F2+F3+F4', 'F3+F4+F5', 'F2+F4+F5', 'F2+SUM(F3:F6)', 'F1+SUM(F2:F5)'])
    expect([text, whole(text)]).toEqual([text, undefined]);
});
