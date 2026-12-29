/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// GAMMA and GAMMA.INV. The expected values come from closed forms: Γ(n) = (n - 1)!,
// Γ(n + 1/2) = (2n)! / (4^n n!) √π, Γ(1/2 - n) = (-4)^n n! / (2n)! √π, and for an integer shape
// the gamma distribution P(3, y) = 1 - e^(-y) (1 + y + y²/2).
import { describe, expect, test } from 'bun:test';
import { near, run, value } from './eval';

const NOT_G = 'function-not-calculated GAMMA';
const NOT_I = 'function-not-calculated GAMMA.INV';

describe('GAMMA', () => {
  test('integers give the exact factorial', () => {
    expect(value('GAMMA(1)')).toBe('1');
    expect(value('GAMMA(2)')).toBe('1');
    expect(value('GAMMA(5)')).toBe('24');
    expect(value('GAMMA(21)')).toBe('2432902008176640000');
  });

  // The shared ln Γ has an absolute error of order 1e-15, so Γ(f) = exp(ln Γ(f)) has a relative
  // error of that order: each case allows 5e-15.
  test('half integers match the closed forms', () => {
    near('GAMMA(0.5)', 1.772453850905516, 5e-15);
    near('GAMMA(1.5)', 0.886226925452758, 5e-15);
    near('GAMMA(10.5)', 1133278.3889487856, 5e-15);
    near('GAMMA(-0.5)', -3.544907701811032, 5e-15);
    near('GAMMA(-1.5)', 2.3632718012073548, 5e-15);
    near('GAMMA(-10.5)', -2.6401218205477163e-7, 1e-14);
  });

  test('the recurrence Γ(x + 1) = x Γ(x) holds', () => {
    const g = (x: number) => Number(value(`GAMMA(${x})`));
    for (const x of [0.25, 1.7, 3.3, 47.9, 150.25])
      expect(Math.abs(g(x + 1) / (x * g(x)) - 1)).toBeLessThan(1e-13);
  });

  test('near a pole the reflection keeps its precision', () => {
    // With ε = 2^-30, Γ(-n + ε) = Γ(1 + ε) / (ε (ε - 1) ... (ε - n)), and
    // Γ(1 + ε) = exp(-γε + π²ε²/12) within 1e-27: exact decimal products give the values.
    near('GAMMA(-3+2^-30)', -178956970.87601961, 1e-13);
    // Below a pole: Γ(-2 - ε) = Γ(1 - ε) / ((-ε)(-ε - 1)(-ε - 2)).
    near('GAMMA(-2-2^-30)', -536870911.5386078, 1e-13);
    // Γ(173 - ε) passes the doubles, so the reflection is computed from logarithms.
    near('GAMMA(-172+2^-30)', 5.030293436504965e-303, 1e-12);
    // Γ(x) Γ(1 - x) = π / sin(πx) at x = -2.3 and x = 0.3.
    const g = (x: string) => Number(value(`GAMMA(${x})`));
    expect(Math.abs((g('-2.3') * g('3.3') * Math.sin(Math.PI * -2.3)) / Math.PI - 1)).toBeLessThan(
      1e-13
    );
  });

  test('poles and the double range', () => {
    for (const x of ['0', '-1', '-2', '-1E10']) expect(value(`GAMMA(${x})`)).toBe('#NUM!');
    expect(value('GAMMA(172)')).toBe('#NUM!');
    expect(value('GAMMA(171.7)')).toBe('#NUM!');
    expect(Number(value('GAMMA(171.6)'))).toBeGreaterThan(1e307);
    // A value below the normal doubles is not stated: refused.
    expect(value('GAMMA(-180.5)')).toBe(NOT_G);
    // Γ(-171.5) is about 2.4E-309, below the normal doubles.
    expect(value('GAMMA(-171.5)')).toBe(NOT_G);
    expect(value('GAMMA(-1E15+0.5)')).toBe(NOT_G);
  });

  test('arguments convert as numbers (design D3)', () => {
    expect(value('GAMMA(Z3)')).toBe('1');
    expect(value('GAMMA(Z2)')).toBe('1');
    expect(value('GAMMA(Z4)')).toBe('#VALUE!');
    expect(value('GAMMA(Z5)')).toBe('#N/A');
    expect(value('GAMMA(Z1)')).toBe('#NUM!');
  });
});

describe('GAMMA.INV', () => {
  test('inverts the closed form of the gamma distribution', () => {
    near('GAMMA.INV(0.32332358381693654,3,2)', 4, 1e-13);
    near('GAMMA.INV(0.00015465307026467165,3,1)', 0.1, 1e-12);
    // The upper half: P(3, 6) = 1 - 25 e^-6.
    near('GAMMA.INV(0.938031195583341,3,1)', 6, 1e-12);
    expect(value('GAMMA.INV(0,3,2)')).toBe('0');
    // Near 1 the search matches the upper tail 1 - p, which the double p gives exactly:
    // Q(3, x) = e^-x (1 + x + x²/2) = 9.99977878279878e-13, solved by exact decimal bisection.
    near('GAMMA.INV(0.999999999999,3,1)', 34.05239764948628, 1e-13);
  });

  test('ranges give #NUM!, and the cases without evidence are refused', () => {
    for (const args of ['-0.1,3,2', '1.1,3,2', '0.5,0,2', '0.5,3,0', '0.5,-1,2'])
      expect(value(`GAMMA.INV(${args})`)).toBe('#NUM!');
    expect(value('GAMMA.INV(1,3,2)')).toBe(NOT_I);
    expect(value('GAMMA.INV(Z4,3,2)')).toBe('#VALUE!');
    expect(value('GAMMA.INV(0.5,Z5,Z4)')).toBe('#N/A');
  });

  test('the search counts its steps and stops at the cap', () => {
    const full = run('GAMMA.INV(0.5,3,2)');
    expect(Number(full.value)).toBeGreaterThan(5);
    expect(run('GAMMA.INV(0.5,3,2)', { maxRunSteps: full.steps }).value).toBe(full.value);
    expect(run('GAMMA.INV(0.5,3,2)', { maxRunSteps: full.steps - 1 }).value).toBe('limit');
  });
});
