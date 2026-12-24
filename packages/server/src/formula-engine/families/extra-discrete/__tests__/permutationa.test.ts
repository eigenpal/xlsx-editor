/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PERMUTATIONA by the signature of `profile.ts`: number ^ number-chosen. Each expected number is
// an exact integer power, rounded once to the nearest double.
import { describe, expect, test } from 'bun:test';
import { calc, refused, value } from './harness';

describe('PERMUTATIONA', () => {
  test('exact powers', () => {
    expect(value('PERMUTATIONA(3,2)')).toBe('9');
    expect(value('PERMUTATIONA(2,2)')).toBe('4');
    expect(value('PERMUTATIONA(10,3)')).toBe('1000');
    expect(value('PERMUTATIONA(2,53)')).toBe('9007199254740992');
    expect(value('PERMUTATIONA(5,0)')).toBe('1');
    expect(value('PERMUTATIONA(0,0)')).toBe('1');
    expect(value('PERMUTATIONA(0,5)')).toBe('0');
    expect(value('PERMUTATIONA(1,1E300)')).toBe('1');
    expect(value('PERMUTATIONA(1E300,1)')).toBe('1e+300');
  });

  test('one rounding of the exact power', () => {
    // 3^34 = 16677181699666569 is odd; the nearest double is 16677181699666568.
    expect(Number(value('PERMUTATIONA(3,34)'))).toBe(16677181699666568);
    // 10^308 rounds once to the double 1e308; a product of rounded doubles can drift.
    expect(Number(value('PERMUTATIONA(10,308)'))).toBe(1e308);
    expect(Number(value('PERMUTATIONA(7,300)'))).toBe(3.38385702007491e253);
    expect(Number(value('PERMUTATIONA(2,1023)'))).toBe(8.98846567431158e307);
  });

  test('a power past the double range is #NUM!', () => {
    expect(value('PERMUTATIONA(2,1024)')).toBe('#NUM!');
    expect(value('PERMUTATIONA(10,309)')).toBe('#NUM!');
    expect(value('PERMUTATIONA(2,1E15)')).toBe('#NUM!');
  });

  test('truncation, conversion and the conditions of PERMUT', () => {
    expect(value('PERMUTATIONA(2.9,3.9)')).toBe('8');
    expect(value('PERMUTATIONA(Z3,Y3)')).toBe('8');
    expect(value('PERMUTATIONA(Z2,5)')).toBe('1');
    expect(value('PERMUTATIONA(Z1,0)')).toBe('1');
    // Unlike PERMUT, number-chosen may pass number.
    expect(value('PERMUTATIONA(2,5)')).toBe('32');
    expect(value('PERMUTATIONA(-1,2)')).toBe('#NUM!');
    expect(value('PERMUTATIONA(2,-1)')).toBe('#NUM!');
    expect(value('PERMUTATIONA(-0.5,2)')).toBe(refused('PERMUTATIONA'));
    expect(value('PERMUTATIONA(2,-0.5)')).toBe(refused('PERMUTATIONA'));
    expect(value('PERMUTATIONA(Z4,2)')).toBe('#VALUE!');
    expect(value('PERMUTATIONA(Z5,1/0)')).toBe('#N/A');
  });

  test('a number that is not a definite integer is not calculated', () => {
    // 4.35*100 is 434.99999999999994, and 435 at 15 significant digits.
    expect(value('PERMUTATIONA(4.35*100,1)')).toBe(refused('PERMUTATIONA'));
    expect(value('PERMUTATIONA(2,0.57*100)')).toBe(refused('PERMUTATIONA'));
    expect(value('PERMUTATIONA(-2,0.57*100)')).toBe('#NUM!');
  });

  test('one step for each factor, at most 1025 factors whatever the arguments', () => {
    // Three nodes and three factors.
    expect(calc('PERMUTATIONA(10,3)').steps).toBe(3 + 3);
    expect(calc('PERMUTATIONA(2,1E15)').steps).toBeLessThanOrEqual(3 + 1025);
    expect(calc('PERMUTATIONA(9007199254740991,1E15)').steps).toBeLessThanOrEqual(3 + 1025);
    expect(calc('PERMUTATIONA(1,1E300)').steps).toBe(3);
    expect(calc('PERMUTATIONA(2,1023)', { limits: { maxRunSteps: 500 } }).value).toBe('limit');
  });
});
