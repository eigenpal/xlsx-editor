/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BESSELI (18.17.7.23), BESSELJ (18.17.7.24), BESSELK (18.17.7.25) and BESSELY (18.17.7.26),
// through the connected function table.
//
// The expected values are independent of the methods under test. For |x| <= 30 they come from
// the power series of J and I, and the series of Y0, Y1, K0 and K1 with the logarithm term,
// summed with 420 significant decimal digits at the exact double of x, then the recurrence on
// the order at that precision. For K at x = 50, 300 and 700, and for J and Y at x = 1000.5 and
// 100000, they come from the asymptotic expansions summed with 80 digits (120 for the order
// recurrence), which agree with the series at x = 30 to all 18 printed digits.
//
// The bound is 4e-15 relative (about 18 units in the last place). Over these inputs the methods
// under test showed at most 1.2e-15 relative, at x = -5.6 (where J0 is 0.027, a tenth of the
// size of J near it) and for Y0(25), so the bound has a margin of about 3. The definition of
// 18.17.7.25 decides the BESSELK values, such as 0.1138938727495334 for K0(2).
import { describe, expect, test } from 'bun:test';
import { MAX_LOOP } from '../bessel';
import { expectClose, numberOf, run, SHARED, value } from './engineering-eval';

const BOUND = 4e-15;

const CASES: readonly (readonly [string, number])[] = [
  ['BESSELI(1,0)', 1.26606587775200841],
  ['BESSELI(1,1)', 5.65159103992485035e-1],
  ['BESSELI(1,2)', 1.35747669767038281e-1],
  ['BESSELI(2,0)', 2.27958530233606727],
  ['BESSELI(-5.6,0)', 4.67375512926372707e1],
  ['BESSELI(2.345,5)', 2.31377922561072646e-2],
  ['BESSELI(0.5,0)', 1.0634833707413236],
  ['BESSELI(0.001,3)', 2.08333346354167007e-11],
  ['BESSELI(-2,3)', -2.12739959239852644e-1],
  ['BESSELI(1.5,0)', 1.64672318977289089],
  ['BESSELI(50,0)', 2.93255378384933618e20],
  ['BESSELI(30,10)', 1.45831809975967133e11],
  ['BESSELI(700,0)', 1.52959334767187368e302],
  ['BESSELI(713,0)', 6.70512826367099637e307],
  ['BESSELI(1,100)', 8.4736740081380794e-189],
  ['BESSELJ(1,0)', 7.65197686557966605e-1],
  ['BESSELJ(1,1)', 4.40050585744933498e-1],
  ['BESSELJ(1,2)', 1.14903484931900474e-1],
  ['BESSELJ(2,0)', 2.23890779141235674e-1],
  ['BESSELJ(-5.6,0)', 2.69708846851143581e-2],
  ['BESSELJ(2.345,5)', 1.46278617478992137e-2],
  ['BESSELJ(0.001,3)', 2.08333320312500353e-11],
  ['BESSELJ(-0.001,3)', -2.08333320312500353e-11],
  ['BESSELJ(0.5,0)', 9.38469807240812859e-1],
  ['BESSELJ(-7.5,1)', -1.3524842757970551e-1],
  ['BESSELJ(12.25,7)', -2.0223927466824243e-1],
  ['BESSELJ(20,10)', 1.86482558023945089e-1],
  ['BESSELJ(26,0)', 1.55999315522421134e-1],
  ['BESSELJ(30,0)', -8.63679835810402113e-2],
  ['BESSELJ(30,1)', -1.18751062616622938e-1],
  ['BESSELJ(30,5)', -1.43240295512077065e-1],
  ['BESSELJ(30,40)', 3.61202360889658518e-4],
  ['BESSELJ(1,50)', 2.90600494817323924e-80],
  ['BESSELJ(1000.5,1)', 1.60277153732033377e-2],
  ['BESSELJ(100000,0)', -1.7192011162359723e-3],
  ['BESSELY(1,0)', 8.82569642156769557e-2],
  ['BESSELY(1,1)', -7.81212821300288685e-1],
  ['BESSELY(1,2)', -1.65068260681625434],
  ['BESSELY(2,0)', 5.10375672649745149e-1],
  ['BESSELY(2.345,5)', -4.98977887509724827],
  ['BESSELY(0.5,0)', -4.44518733506706565e-1],
  ['BESSELY(0.00001,1)', -6.36619772753654834e4],
  ['BESSELY(3,2)', -1.60400393484923742e-1],
  ['BESSELY(25,0)', -1.27249432268006141e-1],
  ['BESSELY(25,3)', 1.17924850396892947e-1],
  ['BESSELY(30,0)', -1.17295731686664031e-1],
  ['BESSELY(30,1)', 8.44255706617472318e-2],
  ['BESSELY(30,10)', 7.50567021223971093e-2],
  ['BESSELY(1,50)', -2.19114281260533906e77],
  ['BESSELY(1000.5,0)', 1.60179749646043278e-2],
  ['BESSELK(1,0)', 4.21024438240708343e-1],
  ['BESSELK(1,1)', 6.01907230197234577e-1],
  ['BESSELK(1,2)', 1.62483889863517739],
  ['BESSELK(2,0)', 1.13893872749533442e-1],
  ['BESSELK(2.345,5)', 3.904137191875102],
  ['BESSELK(0.001,0)', 7.02368880056238165],
  ['BESSELK(0.00001,1)', 9.99999999393557082e4],
  ['BESSELK(0.5,3)', 6.20579095299302566e1],
  ['BESSELK(0.75,2)', 3.14279700068217149],
  ['BESSELK(1.5,0)', 2.13805562647525732e-1],
  ['BESSELK(3,1)', 4.01564311281941838e-2],
  ['BESSELK(30,0)', 2.13247749646305625e-14],
  ['BESSELK(30,10)', 1.0842816942222974e-13],
  ['BESSELK(700,0)', 4.66977643168537712e-306],
  ['BESSELK(700,1)', 4.67311079670796641e-306],
  ['BESSELK(50,50)', 4.00601347664008933e-13],
];

describe('values', () => {
  test.each(CASES)('%s', (formula, expected) => {
    expectClose(numberOf(formula), expected, BOUND);
  });
});

describe('a recurrence past the rescale point', () => {
  test('BESSELK(300,700): e^x K passes 1e250, and ln and exp join the scales', () => {
    // The expected value is the forward recurrence from the asymptotic K0 and K1 at 300, with
    // 120 digits. Joining the scales costs about x * 1e-16 = 3e-14 relative, so the bound is
    // 1e-13, with a margin of about 3; the method under test showed 1e-14.
    expectClose(numberOf('BESSELK(300,700)'), 1.98968753328481048e149, 1e-13);
  });
});

describe('exact values, underflow and overflow', () => {
  test.each([
    ['BESSELJ(0,0)', '1'],
    ['BESSELJ(0,1)', '0'],
    ['BESSELI(0,0)', '1'],
    ['BESSELI(0,3)', '0'],
    // |J_n(x)| and I_n(x) are at most (x/2)^n / n! e^(x^2/(4(n+1))), below the least double.
    ['BESSELJ(1,400)', '0'],
    ['BESSELI(1,400)', '0'],
    ['BESSELJ(1,1E+300)', '0'],
    // e^-x past the least double.
    ['BESSELK(1000,1)', '0'],
    // Past the largest double, which is #NUM! (18.17.5.4).
    ['BESSELI(720,0)', '#NUM!'],
    ['BESSELI(1E+300,0)', '#NUM!'],
    ['BESSELY(1,200)', '#NUM!'],
    ['BESSELK(1,200)', '#NUM!'],
    ['BESSELK(1E-310,1)', '#NUM!'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula)).toBe(expected);
  });
});

describe('arguments', () => {
  test('n is truncated to an integer (each subclause)', () => {
    expectClose(numberOf('BESSELJ(1,1.9)'), 4.40050585744933498e-1, BOUND);
    expectClose(numberOf('BESSELI(1,-0.5)'), 1.26606587775200841, BOUND);
  });

  test('a negative n is #NUM! (each subclause)', () => {
    for (const name of ['BESSELI', 'BESSELJ', 'BESSELK', 'BESSELY'])
      expect(value(`${name}(1,-1)`)).toBe('#NUM!');
    expect(value('BESSELK(-1,-1)')).toBe('#NUM!');
  });

  test('K and Y at 0 and below are not calculated: no subclause gives a value or an error', () => {
    const cells = SHARED;
    expect(value('BESSELK(0,0)')).toBe('function-not-calculated BESSELK');
    expect(value('BESSELY(0,2)')).toBe('function-not-calculated BESSELY');
    expect(value('BESSELK(Z1,0)', { cells })).toBe('function-not-calculated BESSELK');
    expect(value('BESSELK(-1,0)')).toBe('function-not-calculated BESSELK');
    expect(value('BESSELY(-1,0)')).toBe('function-not-calculated BESSELY');
  });

  test('values convert as numbers', () => {
    const cells = SHARED;
    expect(value('BESSELJ(Z1,0)', { cells })).toBe('1');
    expectClose(numberOf('BESSELI(Z2,0)', { cells }), 1.26606587775200841, BOUND);
    expectClose(numberOf('BESSELJ(Z3,0)', { cells }), 2.23890779141235674e-1, BOUND);
    expectClose(numberOf('BESSELY(Y1:Y3,0)', { cells }), 5.10375672649745149e-1, BOUND);
    expectClose(numberOf('BESSELK(1,Z3)', { cells }), 1.62483889863517739, BOUND);
    expect(value('BESSELJ(Z4,0)', { cells })).toBe('#VALUE!');
    expect(value('BESSELJ(Z5,0)', { cells })).toBe('#N/A');
    expect(value('BESSELJ(1,Z5)', { cells })).toBe('#N/A');
    expect(value('BESSELJ(1,)')).toBe('function-not-calculated BESSELJ');
  });
});

describe('work bounds', () => {
  test('a call that needs more than the recurrence bound is not calculated', () => {
    expect(MAX_LOOP).toBe(4096);
    expect(value('BESSELJ(1E+6,5000)')).toBe('function-not-calculated BESSELJ');
    expect(value('BESSELY(10000,5000)')).toBe('function-not-calculated BESSELY');
    expect(value('BESSELK(10000,5000)')).toBe('function-not-calculated BESSELK');
    expect(value('BESSELI(100000,1000)')).toBe('function-not-calculated BESSELI');
  });

  test('each term and each recurrence step is a step', () => {
    expect(run('BESSELJ(30,40)').steps).toBeLessThan(300);
    expect(run('BESSELJ(0.5,0)').steps).toBeLessThan(20);
    expect(run('BESSELK(30,10)').steps).toBeLessThan(100);
    const deep = run('BESSELY(1000,4000)').steps;
    expect(deep).toBeGreaterThan(100);
    expect(deep).toBeLessThan(MAX_LOOP + 100);
  });

  test('a run that passes its step cap stops with no result', () => {
    expect(value('BESSELJ(30,40)', { limits: { maxRunSteps: 50 } })).toBe('limit');
    expect(value('BESSELK(2,0)', { limits: { maxRunSteps: 10 } })).toBe('limit');
  });
});
