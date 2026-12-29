/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BETA.DIST and BETA.INV. The expected values come from closed forms of integer shapes:
// I_z(1, 2) = 1 - (1 - z)² with density 2 (1 - z), and I_z(2, 3) = 6z² - 8z³ + 3z⁴ with density
// 12 z (1 - z)². The examples of 18.17.7.27 give 0.75 and 0.66791152 for the same intervals.
import { describe, expect, test } from 'bun:test';
import { near, run, value } from './eval';

const NOT_D = 'function-not-calculated BETA.DIST';
const NOT_I = 'function-not-calculated BETA.INV';

describe('BETA.DIST', () => {
  test('the cumulative function matches the closed forms', () => {
    near('BETA.DIST(0.5,1,2,TRUE)', 0.75, 1e-15);
    near('BETA.DIST(0.5,1,2,TRUE,-4.5,7.3)', 0.6679115196782534, 1e-14);
    near('BETA.DIST(0.3,2,3,TRUE)', 0.3483, 1e-14);
    near('BETA.DIST(0.3,2,3,1)', 0.3483, 1e-14);
    // An empty A is 0, as in the example of 18.17.7.27.
    near('BETA.DIST(0.5,1,2,TRUE,,2.3)', 1 - (1 - 0.5 / 2.3) ** 2, 1e-14);
  });

  // The density is exp of a sum of logarithms with ln B(a, b): each case allows 5e-15.
  test('the density matches the closed forms', () => {
    near('BETA.DIST(0.5,1,2,FALSE)', 1, 5e-15);
    near('BETA.DIST(0.3,2,3,FALSE)', 1.764, 5e-15);
    near('BETA.DIST(0.5,1,2,FALSE,-4.5,7.3)', 0.09767308244757254, 1e-14);
    near('BETA.DIST(0.3,2,3,0)', 1.764, 1e-14);
  });

  test('the density at an end of the interval is its limit', () => {
    expect(value('BETA.DIST(0,1,2,FALSE)')).toBe('2');
    expect(value('BETA.DIST(0,2,2,FALSE)')).toBe('0');
    expect(value('BETA.DIST(0,0.5,2,FALSE)')).toBe('#NUM!');
    expect(value('BETA.DIST(1,2,1,FALSE)')).toBe('2');
    expect(value('BETA.DIST(1,2,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BETA.DIST(4,1,3,FALSE,4,6)')).toBe('1.5');
    expect(value('BETA.DIST(0,2,3,TRUE)')).toBe('0');
    expect(value('BETA.DIST(1,2,3,TRUE)')).toBe('1');
  });

  test('ranges give #NUM!, an empty B is refused, and arguments convert (design D3)', () => {
    for (const args of [
      '0.5,0,2,TRUE',
      '0.5,1,-1,TRUE',
      '-0.1,1,2,TRUE',
      '1.1,1,2,TRUE',
      '0.5,1,2,TRUE,1,1',
      '0.5,1,2,TRUE,1,0',
    ])
      expect(value(`BETA.DIST(${args})`)).toBe('#NUM!');
    expect(value('BETA.DIST(0.5,1,2,TRUE,0,)')).toBe(NOT_D);
    expect(value('BETA.DIST(0.5,1,2,)')).toBe(NOT_D);
    expect(value('BETA.DIST(0.5,1,2,"x")')).toBe('text-conversion');
    near('BETA.DIST(A1,1,Z3,Z2)', 0.75, 5e-15);
    expect(value('BETA.DIST(Z4,1,2,TRUE)')).toBe('#VALUE!');
    expect(value('BETA.DIST(0.5,Z5,Z4,TRUE)')).toBe('#N/A');
    expect(value('BETA.DIST(0.5,1,2)')).toBe(NOT_D);
  });
});

describe('BETA.INV', () => {
  test('inverts the closed forms on both halves', () => {
    near('BETA.INV(0.75,1,2)', 0.5, 1e-14);
    near('BETA.INV(0.3483,2,3)', 0.3, 1e-13);
    near('BETA.INV(0.6679115196782534,1,2,-4.5,7.3)', 0.5, 1e-13);
    near('BETA.INV(0.5,3,3)', 0.5, 1e-14);
    // For a small z, I_z(2, 3) = 6z² (1 + O(z)), so z = √(p/6) within 1e-4.
    near('BETA.INV(1E-10,2,3)', 4.0825e-6, 1e-4);
    near('BETA.INV(0.75,1,2,,2)', 1, 1e-14);
  });

  test('ranges give #NUM!, an empty B is refused', () => {
    for (const args of [
      '0,1,2',
      '1,1,2',
      '-0.5,1,2',
      '0.5,0,2',
      '0.5,1,0',
      '0.5,1,2,3,3',
      '0.5,1,2,3,2',
    ])
      expect(value(`BETA.INV(${args})`)).toBe('#NUM!');
    expect(value('BETA.INV(0.5,1,2,0,)')).toBe(NOT_I);
    expect(value('BETA.INV(Z4,1,2)')).toBe('#VALUE!');
  });

  test('the search counts its steps and stops at the cap', () => {
    const full = run('BETA.INV(0.3483,2,3)');
    expect(run('BETA.INV(0.3483,2,3)', { maxRunSteps: full.steps }).value).toBe(full.value);
    expect(run('BETA.INV(0.3483,2,3)', { maxRunSteps: full.steps - 1 }).value).toBe('limit');
  });
});
