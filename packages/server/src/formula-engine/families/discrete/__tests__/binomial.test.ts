/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BINOMDIST (ECMA-376 Part 1, 18.17.7.32) and CRITBINOM (18.17.7.64). Each expected number is
// exact, or comes from exact fractions or 60-digit decimals.
import { describe, expect, test } from 'bun:test';
import { calc, near, value } from './harness';

describe('BINOMDIST (18.17.7.32)', () => {
  test('the examples of the subclause and small exact cases', () => {
    expect(value('BINOMDIST(6,10,0.5,FALSE)')).toBe('0.205078125');
    expect(value('BINOMDIST(6,10,0.5,TRUE)')).toBe('0.828125');
    expect(value('BINOMDIST(1,2,0.5,FALSE)')).toBe('0.5');
    expect(value('BINOMDIST(0,2,0.5,TRUE)')).toBe('0.25');
    expect(value('BINOMDIST(2,2,0.5,TRUE)')).toBe('1');
    expect(value('BINOMDIST(0,0,0.3,FALSE)')).toBe('1');
    near('BINOMDIST(3,10,0.3,FALSE)', 0.266827932);
    near('BINOMDIST(3,10,0.3,TRUE)', 0.6496107184);
  });

  test('the probabilities 0 and 1', () => {
    expect(value('BINOMDIST(0,5,0,FALSE)')).toBe('1');
    expect(value('BINOMDIST(1,5,0,FALSE)')).toBe('0');
    expect(value('BINOMDIST(1,5,0,TRUE)')).toBe('1');
    expect(value('BINOMDIST(5,5,1,FALSE)')).toBe('1');
    expect(value('BINOMDIST(4,5,1,TRUE)')).toBe('0');
    expect(value('BINOMDIST(5,5,1,TRUE)')).toBe('1');
  });

  test('large trials and small probabilities', () => {
    near('BINOMDIST(500,1000,0.5,FALSE)', 0.0252250181783608);
    near('BINOMDIST(500,1000,0.5,TRUE)', 0.51261250908918043);
    near('BINOMDIST(999,1000,0.999,TRUE)', 0.63230457522903594);
    near('BINOMDIST(30,1000000,0.00002,FALSE)', 0.0083432442190992627, 1e-12);
    near('BINOMDIST(30,1000000,0.00002,TRUE)', 0.98652615306647107, 1e-13);
    // (1 − 10⁻¹⁶)^(10¹⁵): the probability is read as ln(1 − p), not as 1 − p.
    near('BINOMDIST(0,1E15,1E-16,FALSE)', 0.90483741803595952, 1e-14);
    near('BINOMDIST(0,1E16,1E-17,FALSE)', 0.90483741803595952, 1e-14);
    // C(2m, m) / 4^m for m = 5·10¹⁴.
    near('BINOMDIST(5E14,1E15,0.5,FALSE)', 2.5231325220201594e-8, 1e-12);
  });

  test('the counts truncate toward zero', () => {
    expect(value('BINOMDIST(1.9,2.9,0.5,FALSE)')).toBe('0.5');
    expect(value('BINOMDIST(-0.5,2,0.5,FALSE)')).toBe('0.25');
    // 0.57*100 is 56.99999999999999, and 57 at 15 digits: no integer part is definite.
    for (const call of ['BINOMDIST(0.57*100,100,0.5,TRUE)', 'BINOMDIST(1,0.57*100,0.5,FALSE)'])
      expect(value(call)).toBe('function-not-calculated BINOMDIST');
    // A stated error does not depend on the count.
    expect(value('BINOMDIST(0.57*100,100,2,TRUE)')).toBe('#NUM!');
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('BINOMDIST(3,2,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(-1,2,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,2,1.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,2,-0.1,TRUE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,-2,0.5,TRUE)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    expect(value('BINOMDIST(Z1,2,0.5,FALSE)')).toBe('0.25');
    expect(value('BINOMDIST(Z2,2,0.5,FALSE)')).toBe('0.5');
    expect(value('BINOMDIST(Z3,2,0.5,FALSE)')).toBe('0.25');
    expect(value('BINOMDIST(Z4,2,0.5,FALSE)')).toBe('#VALUE!');
    expect(value('BINOMDIST(Z5,2,0.5,FALSE)')).toBe('#N/A');
    // A range gives its implicit intersection with row 2: Y2 is 2.
    expect(value('BINOMDIST(Y1:Y3,2,0.5,FALSE)')).toBe('0.25');
    expect(value('BINOMDIST(1,Z1,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,Z2,0.5,FALSE)')).toBe('0.5');
    expect(value('BINOMDIST(1,2,Z1,FALSE)')).toBe('0');
    expect(value('BINOMDIST(1,2,Z2,FALSE)')).toBe('0');
    expect(value('BINOMDIST(1,2,Z3,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,2,Y1:Y3,FALSE)')).toBe('#NUM!');
    expect(value('BINOMDIST(1,2,0.5,Z1)')).toBe('0.5');
    expect(value('BINOMDIST(1,2,0.5,Z2)')).toBe('0.75');
    expect(value('BINOMDIST(1,2,0.5,Y1:Y3)')).toBe('0.75');
    expect(value('BINOMDIST(1,2,0.5,1)')).toBe('0.75');
    // A text in a logical context depends on a locale (design D3).
    expect(value('BINOMDIST(1,2,0.5,Z3)')).toBe('text-conversion');
    expect(value('BINOMDIST(1,2,0.5,Z4)')).toBe('text-conversion');
    expect(value('BINOMDIST(1,2,0.5,Z5)')).toBe('#N/A');
    expect(value('BINOMDIST(Z4,2,Z5,FALSE)')).toBe('#N/A');
    expect(value('BINOMDIST(1/0,2,Z5,FALSE)')).toBe('#DIV/0!');
    expect(calc('BINOMDIST(G1,2,0.5,FALSE)').value).toStartWith('input-not-calculated');
  });

  test('a cumulative call past 2^53 − 1 trials is not calculated', () => {
    expect(value('BINOMDIST(1,1E16,1E-17,TRUE)')).toBe('function-not-calculated BINOMDIST');
    expect(value('BINOMDIST(1,9007199254740991,1E-17,TRUE)')).not.toStartWith('function');
  });
});

describe('CRITBINOM (18.17.7.64)', () => {
  test('the examples of the subclause and small cases', () => {
    expect(value('CRITBINOM(6,0.5,0.75)')).toBe('4');
    expect(value('CRITBINOM(12,0.3,0.95)')).toBe('6');
    expect(value('CRITBINOM(2,0.5,0.5)')).toBe('1');
    expect(value('CRITBINOM(0,0.5,0.5)')).toBe('0');
  });

  test('an alpha equal to a cumulative value takes that value', () => {
    // B(0; 2, 1/2) = 1/4, B(6; 10, 1/2) = 53/64, B(9; 10, 1/2) = 1 − 2⁻¹⁰.
    expect(value('CRITBINOM(2,0.5,0.25)')).toBe('0');
    expect(value('CRITBINOM(2,0.5,0.2500001)')).toBe('1');
    expect(value('CRITBINOM(10,0.5,0.828125)')).toBe('6');
    expect(value('CRITBINOM(10,0.5,0.828126)')).toBe('7');
    expect(value('CRITBINOM(10,0.5,0.9990234375)')).toBe('9');
    expect(value('CRITBINOM(10,0.5,0.9990234376)')).toBe('10');
    expect(value('CRITBINOM(10,0.5,0.0009765625)')).toBe('0');
    expect(value('CRITBINOM(10,0.5,0.0009765626)')).toBe('1');
  });

  test('the ends of alpha and of the probability', () => {
    expect(value('CRITBINOM(10,0.5,0)')).toBe('0');
    expect(value('CRITBINOM(10,0.5,1)')).toBe('10');
    // P(X ≤ n − 1) = 1 − 2⁻ⁿ < 1: only n reaches 1, though the terms near n are below a double.
    const all = calc('CRITBINOM(10000,0.5,1)');
    expect(all.value).toBe('10000');
    expect(all.steps).toBeLessThan(50);
    expect(value('CRITBINOM(10,0,1)')).toBe('0');
    expect(value('CRITBINOM(10,1,0.000001)')).toBe('10');
    expect(value('CRITBINOM(10,1,0)')).toBe('0');
  });

  test('large trials', () => {
    expect(value('CRITBINOM(1000,0.5,0.5)')).toBe('500');
    const high = calc('CRITBINOM(1000000,0.3,0.95)');
    expect(high.value).toBe('300754');
    expect(high.steps).toBeLessThan(20000);
    expect(value('CRITBINOM(1000000,0.3,0.05)')).toBe('299246');
    expect(value('CRITBINOM(5000,0.01,0.999999)')).toBe('87');
  });

  test('each condition of the subclause is #NUM!; a fraction of trials is not calculated', () => {
    expect(value('CRITBINOM(-1,0.5,0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,1.5,0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,-0.5,0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,0.5,1.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,0.5,-0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2.5,0.5,0.5)')).toBe('function-not-calculated CRITBINOM');
    expect(value('CRITBINOM(1E16,0.5,0.5)')).toBe('function-not-calculated CRITBINOM');
  });

  test('coercions, references and errors', () => {
    expect(value('CRITBINOM(Z1,0.5,0.5)')).toBe('0');
    expect(value('CRITBINOM(Z2,0.5,0.5)')).toBe('0');
    expect(value('CRITBINOM(Z3,0.5,0.5)')).toBe('1');
    expect(value('CRITBINOM(Y1:Y3,0.5,0.5)')).toBe('1');
    expect(value('CRITBINOM(Z4,0.5,0.5)')).toBe('#VALUE!');
    expect(value('CRITBINOM(Z5,0.5,0.5)')).toBe('#N/A');
    expect(value('CRITBINOM(2,Z1,0.5)')).toBe('0');
    expect(value('CRITBINOM(2,Z2,0.5)')).toBe('2');
    expect(value('CRITBINOM(2,Z3,0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,Y1:Y3,0.5)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,0.5,Z1)')).toBe('0');
    expect(value('CRITBINOM(2,0.5,Z2)')).toBe('2');
    expect(value('CRITBINOM(2,0.5,Z3)')).toBe('#NUM!');
    expect(value('CRITBINOM(2,0.5)')).toBe('function-not-calculated CRITBINOM');
    expect(value('CRITBINOM(2,0.5,)')).toBe('function-not-calculated CRITBINOM');
  });
});
