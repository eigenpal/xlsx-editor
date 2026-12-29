/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The integer arguments of the rearrange family when a formula computes them. The double of
// (1.2-1)*10 is 1.9999999999999996, and its decimal at 15 significant digits is 2. The value
// space of ECMA-376 Part 1, 18.17.5.2 holds the double, and no clause or fixture says which of
// the two a size, a count or a position truncates. So the call is not calculated, with its own
// name, and it reads no cell of its grid.
import { describe, expect, test } from 'bun:test';
import { check, refuse, c, row } from '../../../../workbook-calculation/__tests__/writer-functions';
import { entries } from '../index';
import { across, array, arrayR, evalR } from './rearrange-eval';

/** A1:C3 = 1 to 9, row by row. E1 and F1 have a product with two readings: 28.99... and 29. */
const CELLS = {
  ...across(1, [1, 2, 3, undefined, 0.29, 100]),
  ...across(2, [4, 5, 6]),
  ...across(3, [7, 8, 9]),
};

/** Each integer argument of the family, at `#`, and the array of the call with 2 there. */
const CALLS: readonly (readonly [call: string, whenTwo: string])[] = [
  ['CHOOSECOLS(A1:C3,#)', '{2;5;8}'],
  ['CHOOSECOLS(A1:C3,1,#)', '{1,2;4,5;7,8}'],
  ['CHOOSEROWS(A1:C3,#)', '{4,5,6}'],
  ['CHOOSEROWS(A1:C3,1,#)', '{1,2,3;4,5,6}'],
  ['DROP(A1:C3,#)', '{7,8,9}'],
  ['DROP(A1:C3,,#)', '{3;6;9}'],
  ['EXPAND(A1:B1,#,2,0)', '{1,2;0,0}'],
  ['EXPAND(A1:A2,2,#,0)', '{1,0;4,0}'],
  ['MUNIT(#)', '{1,0;0,1}'],
  ['SEQUENCE(#)', '{1;2}'],
  ['SEQUENCE(1,#)', '{1,2}'],
  ['TAKE(A1:C3,#)', '{1,2,3;4,5,6}'],
  ['TAKE(A1:C3,,#)', '{1,2;4,5;7,8}'],
  ['TOCOL(A1:B1,#)', '{1;2}'],
  ['TOROW(A1:B1,#)', '{1,2}'],
  ['WRAPCOLS(A1:C1,#,0)', '{1,3;2,0}'],
  ['WRAPROWS(A1:C1,#,0)', '{1,2;3,0}'],
];

const nameOf = (call: string) => call.slice(0, call.indexOf('('));

describe('a computed integer argument', () => {
  test('the calls cover each function of the family with an integer argument', () => {
    // HSTACK and VSTACK take grids only.
    const names = [...entries().keys()].filter((name) => name !== 'HSTACK' && name !== 'VSTACK');
    expect([...new Set(CALLS.map(([call]) => nameOf(call)))]).toEqual(names);
  });

  test.each(CALLS)('%s is refused by name when its two readings differ', (call, whenTwo) => {
    const refused = { value: `function-not-calculated ${nameOf(call)}`, reads: [] };
    expect(array(call.replace('#', '2'), CELLS)).toBe(whenTwo);
    // Just below the integer, and just above it for a negative count.
    for (const uncertain of ['(1.2-1)*10', '-(1.2-1)*10'])
      expect(arrayR(call.replace('#', uncertain), CELLS)).toMatchObject(refused);
    // The same through cells. The call reads the two inputs of the product and no grid cell.
    expect(arrayR(call.replace('#', 'E1*F1'), CELLS)).toMatchObject({
      ...refused,
      reads: ['E1', 'F1'],
    });
  });

  test.each(CALLS)('%s calculates when both readings have one integer part', (call, whenTwo) => {
    // (0.8-0.6)*10 is 2.000000000000001, and its decimal at 15 significant digits is 2.
    for (const certain of ['(0.8-0.6)*10', '10/5', '2.9'])
      expect(array(call.replace('#', certain), CELLS)).toBe(whenTwo);
  });

  test('a refusal does not become an error, a fallback or another argument', () => {
    expect(evalR('SUM(TAKE(A1:C3,(1.2-1)*10))', CELLS).value).toBe('function-not-calculated TAKE');
    // The inner call names itself, not the function that takes its array.
    expect(array('DROP(SEQUENCE((1.2-1)*10),1)')).toBe('function-not-calculated SEQUENCE');
    // An error argument still stops the call before the reading of a number.
    expect(array('SEQUENCE((1.2-1)*10,1/0)')).toBe('#DIV/0!');
    // The start and the step of SEQUENCE are not integers, so they keep their double.
    expect(array('SEQUENCE(1,2,(1.2-1)*10,1)')).toBe('{1.9999999999999996,2.9999999999999996}');
  });
});

/** A2:A5 = 10, 20, 30, 40. B1 and C1 have the product 28.999999999999996. */
const SHEET = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('B1', 0.29), c('C1', 100)]) +
      [10, 20, 30, 40].map((value, i) => row(i + 2, [c(`A${i + 2}`, value)])).join(''),
  },
];

test('a saved workbook keeps the stored value of a call with an uncertain size', () => {
  refuse('SUM(_xlfn.SEQUENCE(Inputs!B1*Inputs!C1))', 'function-not-calculated', SHEET);
  refuse('SUM(_xlfn.MUNIT(Inputs!B1*Inputs!C1))', 'function-not-calculated', SHEET);
  refuse('SUM(_xlfn.TAKE(Inputs!A2:A5,(1.2-1)*10))', 'function-not-calculated', SHEET);
  refuse('IFERROR(SUM(_xlfn.TAKE(Inputs!A2:A5,(1.2-1)*10)),0)', 'function-not-calculated', SHEET);
});

// ROUND (ECMA-376 Part 1, 18.17.7.278) reads the decimal at 15 significant digits (design D3).
test('a saved workbook calculates a call after ROUND decides its size', () => {
  check('SUM(_xlfn.SEQUENCE(ROUND(Inputs!B1*Inputs!C1,0)))', 435, SHEET);
  check('SUM(_xlfn.TAKE(Inputs!A2:A5,ROUND((1.2-1)*10,0)))', 30, SHEET);
});
