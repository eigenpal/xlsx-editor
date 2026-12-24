/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rounding to multiples of the additional math family. CEILING rounds toward +infinity and
// FLOOR toward -infinity, to a multiple of a positive significance. Each expected value is that
// multiple, worked out by hand.
import { describe, expect, test } from 'bun:test';
import { check, refused, run, value } from './eval';

describe('additional math family: multiples', () => {
  test('CEILING.PRECISE and FLOOR.PRECISE: direction for both signs', () => {
    check([
      ['CEILING.PRECISE(4.3)', 5],
      ['CEILING.PRECISE(-4.3)', -4],
      ['CEILING.PRECISE(4.3,2)', 6],
      ['CEILING.PRECISE(-4.3,2)', -4],
      ['CEILING.PRECISE(4)', 4],
      ['CEILING.PRECISE(0)', 0],
      ['FLOOR.PRECISE(4.3)', 4],
      ['FLOOR.PRECISE(-4.3)', -5],
      ['FLOOR.PRECISE(4.3,2)', 4],
      ['FLOOR.PRECISE(-4.3,2)', -6],
      ['FLOOR.PRECISE(-4)', -4],
    ]);
  });

  test('CEILING.MATH and FLOOR.MATH without a mode', () => {
    check([
      ['CEILING.MATH(6.7)', 7],
      ['CEILING.MATH(-8.1,2)', -8],
      ['CEILING.MATH(24.3,5)', 25],
      ['FLOOR.MATH(6.7)', 6],
      ['FLOOR.MATH(-8.1,2)', -10],
      ['FLOOR.MATH(24.3,5)', 20],
    ]);
  });

  test('decimal significances are exact in the 15-digit decimal form', () => {
    check([
      ['CEILING.PRECISE(1.5,0.1)', 1.5],
      ['FLOOR.PRECISE(1.5,0.1)', 1.5],
      ['CEILING.PRECISE(0.3,0.1)', 0.3],
      ['FLOOR.PRECISE(0.7,0.1)', 0.7],
      ['CEILING.MATH(2.01,0.01)', 2.01],
      ['FLOOR.MATH(-0.35,0.05)', -0.35],
      ['CEILING.PRECISE(1.21,0.1)', 1.3],
      ['FLOOR.PRECISE(1.29,0.1)', 1.2],
    ]);
  });

  test('a significance of 0 or less, an empty significance and any mode are refused', () => {
    check([
      ['CEILING.PRECISE(4.3,0)', refused('CEILING.PRECISE')],
      ['CEILING.PRECISE(4.3,-2)', refused('CEILING.PRECISE')],
      ['FLOOR.PRECISE(4.3,-0)', refused('FLOOR.PRECISE')],
      ['CEILING.MATH(4.3,Z1)', refused('CEILING.MATH')],
      ['CEILING.PRECISE(4.3,)', refused('CEILING.PRECISE')],
      ['FLOOR.MATH(4.3,)', refused('FLOOR.MATH')],
      ['CEILING.MATH(-4.3,1,0)', refused('CEILING.MATH')],
      ['CEILING.MATH(4.3,1,1)', refused('CEILING.MATH')],
      ['FLOOR.MATH(-4.3,1,0)', refused('FLOOR.MATH')],
      ['FLOOR.MATH(4.3,1,-1)', refused('FLOOR.MATH')],
      ['CEILING.PRECISE(1,1,0)', refused('CEILING.PRECISE')],
      ['FLOOR.PRECISE(1,1,0)', refused('FLOOR.PRECISE')],
      ['CEILING.MATH(1,1,0,0)', refused('CEILING.MATH')],
      ['FLOOR.MATH()', refused('FLOOR.MATH')],
    ]);
  });

  test('a mode is refused before any argument value, an error included', () => {
    expect(value('CEILING.MATH(Z5,1,0)')).toBe(refused('CEILING.MATH'));
    expect(value('FLOOR.MATH(1,Z5,0)')).toBe(refused('FLOOR.MATH'));
    expect(value('FLOOR.MATH(1,1,Z5)')).toBe(refused('FLOOR.MATH'));
    // Without a mode, the error stops the call.
    expect(value('CEILING.MATH(1,Z5)')).toBe('#N/A');
  });

  test('coercion by design D3, error order and the double range', () => {
    check([
      ['CEILING.PRECISE(Z3)', 2],
      ['CEILING.PRECISE(Z2)', 1],
      ['CEILING.PRECISE(Z1)', 0],
      ['CEILING.PRECISE(Z4)', '#VALUE!'],
      ['FLOOR.PRECISE(Z5,1/0)', '#N/A'],
      ['FLOOR.PRECISE(1/0,Z5)', '#DIV/0!'],
      ['FLOOR.PRECISE(Z5,COT(0))', refused('COT')],
      // The quotient overflows but the rounded multiple still fits.
      ['CEILING.PRECISE(1E+308,1E-308)', 1e308],
      ['FLOOR.PRECISE(1E-300,1E+300)', 0],
      // The quotient 1E-600 underflows; it keeps the sign of x.
      ['CEILING.PRECISE(1E-300,1E+300)', 1e300],
      ['FLOOR.PRECISE(-1E-300,1E+300)', -1e300],
      ['CEILING.PRECISE(-1E-300,1E+300)', 0],
      ['FLOOR.MATH(1E-300,1E+300)', 0],
      ['CEILING.MATH(5E-324,1)', 1],
    ]);
  });

  test('each call does a fixed amount of work', () => {
    expect(run('CEILING.PRECISE(1E+300,1E-300)').steps).toBe(3);
  });
});
