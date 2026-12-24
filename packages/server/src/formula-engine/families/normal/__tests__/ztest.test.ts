/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ZTEST (ECMA-376 Part 1, 18.17.7.356). Tolerances as in `calls.test.ts`: half a unit of the last
// stated digit for an example of ECMA-376, and 2×10^-14 relative for the formula of the subclause
// in 70-digit decimals.
import { describe, expect, test } from 'bun:test';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { evalNormal, near, PROBES, value, within } from './normal-eval';

const EXACT = 2e-14;

const cases = (
  rows: readonly (readonly [string, string])[],
  cells?: Record<string, MemoryCell>
) => {
  for (const [formula, want] of rows) {
    expect([formula, value(formula, cells ? { cells } : {})]).toEqual([formula, want]);
  }
};

describe('the examples and the formula of 18.17.7.356', () => {
  test('the examples', () => {
    within('ZTEST({3,6,7,8,6,5,4,2,1,9},4)', 0.090574197, 5e-10);
    within('ZTEST({3,6,7,8,6,5,4,2,1,9},6)', 0.863043389, 5e-10);
    near('ZTEST({3,6,7,8,6,5,4,2,1,9},4)', 0.09057419685136377, EXACT);
    near('ZTEST({3,6,7,8,6,5,4,2,1,9},6)', 0.8630433891295299, EXACT);
  });

  test('the probe cells and the optional sigma', () => {
    cases([
      ['ZTEST({1,2,3},2,1)', '0.5'],
      ['ZTEST({1,2,3},2)', '0.5'],
      ['ZTEST({1,2,3},Z3,1)', '0.5'],
      ['ZTEST({1,2,3},Y1:Y3,1)', '0.5'],
      ['ZTEST({1,2,3},2,Z2)', '0.5'],
      ['ZTEST({1,2,3},2,Z3)', '0.5'],
      ['ZTEST({1,2,3},2,Y1:Y3)', '0.5'],
      ['ZTEST({1,2,3},Z4,1)', '#VALUE!'],
      ['ZTEST({1,2,3},Z5,1)', '#N/A'],
      ['ZTEST({1,2,3},2,Z4)', '#VALUE!'],
      ['ZTEST({1,2,3},2,Z5)', '#N/A'],
      ['ZTEST({1},1)', '#DIV/0!'],
    ]);
    // z is 2√3. The formula subtracts from 1, so the result has the spacing of doubles at 1.
    within('ZTEST({1,2,3},Z1,1)', 0.00026600275256962483, 2 ** -53);
    near('ZTEST({1,2,3},Z2,1)', 0.0416322583317752, EXACT);
  });
});

describe('the stated domain error of ECMA-376', () => {
  test('sigma of 0 or less is #NUM!, and an empty sigma is 0', () => {
    cases([
      ['ZTEST({1,2,3},2,0)', '#NUM!'],
      ['ZTEST({1,2,3},2,-1)', '#NUM!'],
      ['ZTEST({1,2,3},2,Z1)', '#NUM!'],
      ['ZTEST({1,2,3},2,)', '#NUM!'],
    ]);
  });
});

describe('references and arrays', () => {
  test('a reference reads its existing numbers only, and skips other values', () => {
    const cells: Record<string, MemoryCell> = {
      ...PROBES,
      A1: 3,
      A2: 6,
      A3: 7,
      A5: 8,
      A6: 'text',
      A7: true,
      A9: 6,
      A10: 5,
      A20: 4,
      A21: 2,
      A30: 1,
      A40: 9,
    };
    near('ZTEST(A1:A40,4)', 0.09057419685136377, EXACT, { cells });
    near('ZTEST(A:A,4)', 0.09057419685136377, EXACT, { cells });
    // 10 numbers in 12 existing cells: a whole column costs the existing cells, not the grid.
    const column = evalNormal('ZTEST(A:A,4)', { cells });
    expect(column.steps).toBeLessThan(400);
  });

  test('an array constant skips its text and logical values', () => {
    near('ZTEST({3,6,7,8,"x",6,5,TRUE,4,2,1,9},4)', 0.09057419685136377, EXACT);
  });

  test('a value written as the array counts as AVERAGE counts it', () => {
    cases([
      ['ZTEST(TRUE,1,1)', '0.5'],
      ['ZTEST("2",2,1)', '0.5'],
      ['ZTEST("x",2,1)', '#VALUE!'],
      ['ZTEST(5,4)', '#DIV/0!'],
    ]);
    // z = 1: 1 - NORMSDIST(1).
    near('ZTEST(5,4,1)', 0.15865525393145705, EXACT);
  });

  test('an error inside the array, and an empty array, are not calculated', () => {
    cases([
      ['ZTEST({1,#N/A,3},2,1)', 'function-not-calculated ZTEST'],
      ['ZTEST(A1:A3,2,1)', 'function-not-calculated ZTEST'],
      ['ZTEST(A1:A3,2)', 'function-not-calculated ZTEST'],
      ['ZTEST({"a","b"},2,1)', 'function-not-calculated ZTEST'],
    ]);
    const cells = { A1: 1, A2: { error: '#DIV/0!' as const }, A3: 3 };
    cases([['ZTEST(A1:A3,2,1)', 'function-not-calculated ZTEST']], cells);
  });

  test('equal numbers with no sigma divide by zero', () => {
    cases([
      ['ZTEST({2,2,2},2)', '#DIV/0!'],
      ['ZTEST({2,2,2},1)', '#DIV/0!'],
    ]);
    // The z of `ZTEST({1,2,3},Z2,1)`: a mean of 2, a test-value of 1, and sigma 1 over √3.
    near('ZTEST({2,2,2},1,1)', 0.0416322583317752, EXACT);
  });
});

describe('boundaries and limits', () => {
  test('balanced extremes have probability one half, and a far z gives 0 or 1', () => {
    cases([
      ['ZTEST({1E+308,-1E+308},0)', '0.5'],
      ['ZTEST({1E+200,-1E+200},0)', '0.5'],
      ['ZTEST({1,2,3},-1E+300,1)', '0'],
      ['ZTEST({1,2,3},1E+300,1)', '1'],
      ['ZTEST({1,2,3},2,1E-300)', '0.5'],
    ]);
  });

  test('the stop order: an unsupported value first, then the leftmost error', () => {
    cases([
      ['ZTEST({1,2},1/0,SQRT(2))', 'function-not-calculated SQRT'],
      ['ZTEST({1,#N/A},1/0,1)', 'function-not-calculated ZTEST'],
      ['ZTEST(1/0,Z5,1)', '#DIV/0!'],
      ['ZTEST({1,2},Z5,1/0)', '#N/A'],
    ]);
  });

  test('charge each visited number once more when a sample needs its square', () => {
    const cells: Record<string, MemoryCell> = {};
    for (let i = 1; i <= 3000; i += 1) cells[`A${i}`] = i % 7;
    expect(value('ZTEST(A1:A3000,3)', { cells, limits: { maxRunSteps: 2000 } })).toBe('limit');
    const full = evalNormal('ZTEST(A1:A3000,3)', { cells });
    expect(full.value).not.toBe('limit');
    const known = evalNormal('ZTEST(A1:A3000,3,2)', { cells });
    expect(known.steps).toBeGreaterThanOrEqual(3000);
    expect(known.steps).toBeLessThan(3500);
    expect(full.steps).toBeGreaterThanOrEqual(6000);
    expect(full.steps).toBeLessThan(6500);
    expect(value('ZTEST(A1:A3000,3)', { cells, limits: { maxRunSteps: full.steps - 1 } })).toBe(
      'limit'
    );
  });
});
