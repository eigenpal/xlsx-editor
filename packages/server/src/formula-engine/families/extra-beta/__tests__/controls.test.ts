/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bounded controls of the extra beta family: a kernel that does not converge in its bound is
// refused with the called name, each call stops at the step cap of the run (design D6), the
// family takes one value per parameter, and large or small arguments keep their precision.
import { describe, expect, test } from 'bun:test';
import { MAX_TERMS } from '../../distributions/special';
import { near, run, value } from './eval';

describe('bounds', () => {
  test('a kernel past its term bound is refused with the called name', () => {
    for (const [text, name] of [
      ['BETA.DIST(0.5,1E12,1E12,TRUE)', 'BETA.DIST'],
      ['BETA.INV(0.3,1E12,1E12)', 'BETA.INV'],
      ['GAMMA.DIST(1E12,1E12,1,TRUE)', 'GAMMA.DIST'],
      ['GAMMA.INV(0.3,1E12,1)', 'GAMMA.INV'],
    ] as const) {
      const r = run(text);
      expect(r.value).toBe(`function-not-calculated ${name}`);
      expect(r.steps).toBeLessThanOrEqual(MAX_TERMS + 16);
    }
  });

  test('an inverse whose root is not a double gives the nearest number (18.17.5.4)', () => {
    // The roots are near 1E-300000, and nearer to 1 than 2^-53.
    expect(value('GAMMA.INV(1E-300,0.001,1)')).toBe('0');
    expect(value('BETA.INV(0.999999999,0.01,0.01)')).toBe('1');
  });

  test('GAMMA counts one step for each factor and stops at the cap', () => {
    const full = run('GAMMA(150.5)');
    expect(full.steps).toBeGreaterThan(149);
    expect(run('GAMMA(150.5)', { maxRunSteps: full.steps }).value).toBe(full.value);
    expect(run('GAMMA(150.5)', { maxRunSteps: full.steps - 1 }).value).toBe('limit');
    // A huge argument stops its product at the double range, not at its size.
    const huge = run('GAMMA(1E300)');
    expect(huge.value).toBe('#NUM!');
    expect(huge.steps).toBeLessThan(200);
  });

  test('each parameter takes one value', () => {
    expect(value('SUM(GAMMA({1,2,3}))')).toBe('outside-subset array-operation');
    expect(value('GAMMA({4,5})')).toBe('6');
  });
});

describe('precision at the edges', () => {
  test('Γ(x) = 1/x - γ + O(x) near 0', () => {
    near('GAMMA(1E-300)', 1e300, 4e-16);
    near('GAMMA(1E-8)', 1e8 - 0.5772156649015329, 5e-15);
    expect(value('GAMMA(1E-310)')).toBe('#NUM!');
  });

  test('the density of Beta(a, a) at 1/2 tends to √(4a/π)', () => {
    // f(1/2) = 2 Γ(a + 1/2) / (√π Γ(a)) = √(4a/π) (1 - 1/(8a) + O(a^-2)), by the duplication
    // formula.
    near('BETA.DIST(0.5,1E8,1E8,FALSE)', Math.sqrt(4e8 / Math.PI) * (1 - 1 / 8e8), 1e-14);
    // For a = 50 the exact value is 2 (99!! / 2^50) / 49!.
    near('BETA.DIST(0.5,50,50,FALSE)', 7.958923738717876, 1e-13);
  });
});
