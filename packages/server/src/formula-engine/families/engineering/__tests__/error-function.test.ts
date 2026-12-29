/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// DELTA (18.17.7.88), GESTEP (18.17.7.136), ERF (18.17.7.108), ERFC (18.17.7.109) and the
// extension names ERF.PRECISE and ERFC.PRECISE, through the connected function table.
//
// The expected values of erf and erfc come from the positive series of erf, summed with 400
// significant decimal digits at the exact double of each input, independently of the methods
// under test. The bound is 1e-15 relative (about 4.5 units in the last place). The methods under
// test showed at most 3.5e-16 relative over these inputs, so the bound has a margin of about 3.
import { describe, expect, test } from 'bun:test';
import { expectClose, numberOf, run, SHARED, value } from './engineering-eval';

const BOUND = 1e-15;

describe('DELTA and GESTEP', () => {
  test.each([
    // The examples of the subclauses.
    ['DELTA(10.5,10.5)', '1'],
    ['DELTA(10.5,10.6)', '0'],
    ['DELTA(10.5)', '0'],
    ['DELTA(0)', '1'],
    ['GESTEP(5.6,-4.3)', '1'],
    ['GESTEP(5.6,5.6)', '1'],
    ['GESTEP(-5.6)', '0'],
    // An empty second argument is omitted, and arguments convert as numbers.
    ['DELTA(1,)', '0'],
    ['GESTEP(1,)', '1'],
    ['DELTA(Z2,1)', '1'],
    ['DELTA(Z3,1)', '0'],
    ['DELTA(Z1,0)', '1'],
    ['GESTEP(1,Z3)', '0'],
    ['GESTEP(Y1:Y3,2)', '1'],
    ['DELTA("x",1)', '#VALUE!'],
    ['GESTEP("x")', '#VALUE!'],
    ['DELTA(1,Z5)', '#N/A'],
    // Boundaries: equal doubles only, and the sign of zero does not count.
    ['DELTA(0.1+0.2,0.3)', '0'],
    ['DELTA(-0,0)', '1'],
    ['GESTEP(-1E-300)', '0'],
    ['GESTEP(1E+308,1E+308)', '1'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula, { cells: SHARED })).toBe(expected);
  });
});

describe('ERF and ERFC values', () => {
  test.each([
    ['ERF(0.1)', 1.12462916018284897e-1],
    ['ERF(0.5)', 5.20499877813046519e-1],
    ['ERF(1)', 8.42700792949714894e-1],
    ['ERF(1,)', 8.42700792949714894e-1],
    ['ERF(0,1.345)', 9.42844171087855898e-1],
    ['ERF(2)', 9.95322265018952712e-1],
    ['ERF(3)', 9.99977909503001361e-1],
    ['ERF(1,2)', 1.52621472069237873e-1],
    ['ERF(0.25,0.75)', 4.34829243485278183e-1],
    // Both bounds past 0.5: the difference of erfc keeps the digits (18.17.7.108 example).
    ['ERF(1.234,4.5432)', 8.09605829105097957e-2],
    ['ERFC(0.1)', 8.87537083981715047e-1],
    ['ERFC(0.5)', 4.79500122186953481e-1],
    ['ERFC(1)', 1.57299207050285134e-1],
    ['ERFC(1.234)', 8.09605830423315853e-2],
    ['ERFC(2)', 4.67773498104726623e-3],
    ['ERFC(3)', 2.20904969985854412e-5],
    ['ERFC(6)', 2.15197367124989128e-17],
    ['ERFC(26)', 5.66319240885614319e-296],
  ])('%s', (formula, expected) => {
    expectClose(numberOf(formula), expected, BOUND);
  });

  test('exact values at the ends', () => {
    expect(value('ERF(0)')).toBe('0');
    expect(value('ERFC(0)')).toBe('1');
    expect(value('ERF(1,1)')).toBe('0');
    // 1 - erf(6) is 2.2e-17, below half a unit in the last place of 1.
    expect(value('ERF(6)')).toBe('1');
    // erfc(27.5) is below the least double: it rounds to 0.
    expect(value('ERFC(27.5)')).toBe('0');
    expect(value('ERFC(1E+300)')).toBe('0');
    expect(value('ERF(1E+300)')).toBe('1');
  });

  test('blank, logical, text and range arguments convert as numbers', () => {
    // An empty upper bound is 0: ERF(1, 0) = -erf(1).
    expectClose(numberOf('ERF(1,Z1)', { cells: SHARED }), -8.42700792949714894e-1, BOUND);
    expect(value('ERF(Z2,1)', { cells: SHARED })).toBe('0');
    expectClose(numberOf('ERFC(Z3)', { cells: SHARED }), 4.67773498104726623e-3, BOUND);
    expect(value('ERF(Y1:Y3,2)', { cells: SHARED })).toBe('0');
    expect(value('ERF(Z4)', { cells: SHARED })).toBe('#VALUE!');
    expect(value('ERF(1,Z5)', { cells: SHARED })).toBe('#N/A');
  });
});

describe('the conditions of the subclauses', () => {
  test.each(['ERF(-1)', 'ERF(1,-1)', 'ERF(-1,1)', 'ERFC(-1)', 'ERFC(-1E-300)'])(
    '%s is #NUM!: a negative bound',
    (formula) => {
      expect(value(formula)).toBe('#NUM!');
    }
  );
});

describe('the extension names', () => {
  test('they need the extensions option', () => {
    expect(value('ERF.PRECISE(1)')).toBe('function-not-calculated ERF.PRECISE');
    expect(value('ERFC.PRECISE(1)')).toBe('function-not-calculated ERFC.PRECISE');
  });

  test('with the option they follow the definition for every real number', () => {
    const options = { options: { extensions: true } };
    expectClose(numberOf('ERF.PRECISE(1)', options), 8.42700792949714894e-1, BOUND);
    expectClose(numberOf('_xlfn.ERF.PRECISE(-1)', options), -8.42700792949714894e-1, BOUND);
    expectClose(numberOf('ERFC.PRECISE(-1)', options), 1.84270079294971489, BOUND);
    expectClose(numberOf('ERFC.PRECISE(2)', options), 4.67773498104726623e-3, BOUND);
    expect(value('ERFC.PRECISE(-30)', options)).toBe('2');
    expect(value('ERF.PRECISE(1,2)', options)).toBe('function-not-calculated ERF.PRECISE');
  });
});

describe('work bounds', () => {
  test('the slowest continued fraction, at 0.5, takes a bounded count of steps', () => {
    const steps = run('ERFC(0.5)').steps;
    expect(steps).toBeGreaterThan(300);
    expect(steps).toBeLessThan(400);
    expect(run('ERFC(10)').steps).toBeLessThan(40);
  });

  test('a run that passes its step cap stops with no result', () => {
    expect(value('ERFC(0.5)', { limits: { maxRunSteps: 100 } })).toBe('limit');
    expect(value('ERF(2)', { limits: { maxRunSteps: 10 } })).toBe('limit');
  });
});
