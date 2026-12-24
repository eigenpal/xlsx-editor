/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// EXPONDIST (ECMA-376 Part 1, 18.17.7.114) and WEIBULL (18.17.7.346). Each expected number comes
// from 60-digit decimals.
import { describe, expect, test } from 'bun:test';
import { near, value } from './harness';

const E1 = 0.36787944117144233;
const ONE_MINUS_E1 = 0.63212055882855767;
const ONE_MINUS_E2 = 0.8646647167633873;

describe('EXPONDIST (18.17.7.114)', () => {
  test('the examples of the subclause and small cases', () => {
    near('EXPONDIST(0.2,10,FALSE)', 1.353352832366127, 1e-15);
    near('EXPONDIST(2.3,1.5,TRUE)', 0.96825436362193207, 1e-15);
    near('EXPONDIST(1,1,TRUE)', ONE_MINUS_E1, 1e-15);
    expect(value('EXPONDIST(0,1,TRUE)')).toBe('0');
    expect(value('EXPONDIST(0,2,FALSE)')).toBe('2');
    // 1 − e^(−t) keeps the digits of a small t.
    near('EXPONDIST(1E-20,1,TRUE)', 1e-20, 1e-15);
    expect(value('EXPONDIST(1000,1,FALSE)')).toBe('0');
    expect(value('EXPONDIST(1000,1,TRUE)')).toBe('1');
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('EXPONDIST(-1,1,TRUE)')).toBe('#NUM!');
    expect(value('EXPONDIST(1,0,TRUE)')).toBe('#NUM!');
    expect(value('EXPONDIST(1,-1,FALSE)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    expect(value('EXPONDIST(Z1,1,TRUE)')).toBe('0');
    near('EXPONDIST(Z2,1,TRUE)', ONE_MINUS_E1, 1e-15);
    near('EXPONDIST(Z3,1,TRUE)', ONE_MINUS_E2, 1e-15);
    near('EXPONDIST(Y1:Y3,1,TRUE)', ONE_MINUS_E2, 1e-15);
    expect(value('EXPONDIST(Z4,1,TRUE)')).toBe('#VALUE!');
    expect(value('EXPONDIST(Z5,1,TRUE)')).toBe('#N/A');
    expect(value('EXPONDIST(1,Z1,TRUE)')).toBe('#NUM!');
    near('EXPONDIST(1,Z3,TRUE)', ONE_MINUS_E2, 1e-15);
    near('EXPONDIST(1,1,Z1)', E1, 1e-15);
    near('EXPONDIST(1,1,Z2)', ONE_MINUS_E1, 1e-15);
    near('EXPONDIST(1,1,Y1:Y3)', ONE_MINUS_E1, 1e-15);
    expect(value('EXPONDIST(1,1,Z3)')).toBe('text-conversion');
    expect(value('EXPONDIST(1,1)')).toBe('function-not-calculated EXPONDIST');
  });
});

describe('WEIBULL (18.17.7.346)', () => {
  test('the examples of the subclause and small cases', () => {
    near('WEIBULL(105,20,100,TRUE)', 0.92958139006927676, 1e-15);
    near('WEIBULL(105,20,100,FALSE)', 0.035588864024504382, 1e-14);
    near('WEIBULL(1,1,1,TRUE)', ONE_MINUS_E1, 1e-15);
    near('WEIBULL(1,1,1,FALSE)', E1, 1e-15);
    near('WEIBULL(1,2,3,FALSE)', 0.19885318151430439, 1e-15);
    near('WEIBULL(1,2,3,TRUE)', 0.10516068318563022, 1e-15);
    near('WEIBULL(1E-10,1,1,TRUE)', 9.9999999995e-11, 1e-15);
  });

  test('the density at 0, and extreme scales', () => {
    expect(value('WEIBULL(0,1,1,TRUE)')).toBe('0');
    expect(value('WEIBULL(0,1,2,FALSE)')).toBe('0.5');
    expect(value('WEIBULL(0,2,1,FALSE)')).toBe('0');
    // The density of α < 1 at 0 is unbounded: no number.
    expect(value('WEIBULL(0,0.5,1,FALSE)')).toBe('#NUM!');
    expect(value('WEIBULL(1E300,2,1E-300,FALSE)')).toBe('0');
    expect(value('WEIBULL(1E300,2,1E-300,TRUE)')).toBe('1');
    near('WEIBULL(1E-300,1,1E-300,FALSE)', 3.6787944117144232e299, 1e-14);
    // x/β = 10⁻⁴⁰⁰ is below the smallest double: (0.5/β) (x/β)^(−0.5) e^(−(x/β)^0.5) = 0.5.
    near('WEIBULL(1E-200,0.5,1E200,FALSE)', 0.5, 1e-12);
    near('WEIBULL(1E-200,0.5,1E200,TRUE)', 1e-200, 1e-15);
    expect(value('WEIBULL(1E300,0.5,1E-300,TRUE)')).toBe('1');
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('WEIBULL(-1,1,1,TRUE)')).toBe('#NUM!');
    expect(value('WEIBULL(1,0,1,TRUE)')).toBe('#NUM!');
    expect(value('WEIBULL(1,1,0,TRUE)')).toBe('#NUM!');
    expect(value('WEIBULL(1,1,-1,FALSE)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    expect(value('WEIBULL(Z1,1,1,TRUE)')).toBe('0');
    near('WEIBULL(Z2,1,1,TRUE)', ONE_MINUS_E1, 1e-15);
    near('WEIBULL(Z3,1,1,TRUE)', ONE_MINUS_E2, 1e-15);
    near('WEIBULL(Y1:Y3,1,1,TRUE)', ONE_MINUS_E2, 1e-15);
    expect(value('WEIBULL(Z4,1,1,TRUE)')).toBe('#VALUE!');
    expect(value('WEIBULL(Z5,1,1,TRUE)')).toBe('#N/A');
    expect(value('WEIBULL(1,Z1,1,TRUE)')).toBe('#NUM!');
    near('WEIBULL(1,Z3,1,TRUE)', ONE_MINUS_E1, 1e-15);
    expect(value('WEIBULL(1,1,Z1,TRUE)')).toBe('#NUM!');
    near('WEIBULL(1,1,Z3,TRUE)', 0.39346934028736658, 1e-15);
    near('WEIBULL(1,1,Y1:Y3,TRUE)', 0.39346934028736658, 1e-15);
    near('WEIBULL(1,1,1,Z1)', E1, 1e-15);
    near('WEIBULL(1,1,1,Y1:Y3)', ONE_MINUS_E1, 1e-15);
    expect(value('WEIBULL(1,1,1,Z3)')).toBe('text-conversion');
    expect(value('WEIBULL(1,1,1)')).toBe('function-not-calculated WEIBULL');
  });
});
