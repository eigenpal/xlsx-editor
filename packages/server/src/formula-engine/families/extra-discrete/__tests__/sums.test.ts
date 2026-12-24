/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The range sum of the extra discrete family on its own: a walk out from the mode, where a mode
// that is off by a few counts only adds terms, and never stops a walk before the sum is complete.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { binomialTerms, hypergeometricTerms, rangeSum, type Terms } from '../sums';

const counter = () => new RunCounter(resolveEngineLimits({}));

/** The same terms with the mode moved by `shift`. */
const shifted = (terms: Terms, shift: number): Terms => ({
  mass: (k) => terms.mass(k),
  up: (k) => terms.up(k),
  mode: terms.mode + shift,
});

describe('rangeSum', () => {
  test('the binomial terms of 20 trials of 1/2 sum to exact fractions', () => {
    const c = counter();
    const terms = binomialTerms(20, 0.5, 0.5, c);
    // C(20, k) / 2^20 summed over 5..15 is 1036184 / 1048576.
    expect(rangeSum(terms, 5, 15, c)).toBe(1036184 / 1048576);
    expect(rangeSum(terms, 0, 3, c)).toBe(1351 / 1048576);
  });

  test('a mode off by a few counts gives the same sum', () => {
    for (const shift of [-3, -1, 1, 3]) {
      const c = counter();
      const terms = shifted(binomialTerms(20, 0.5, 0.5, c), shift);
      expect(rangeSum(terms, 5, 15, c)).toBeCloseTo(1036184 / 1048576, 15);
      expect(rangeSum(terms, 0, 20, c)).toBeCloseTo(1, 15);
    }
    for (const shift of [-3, 3]) {
      const c = counter();
      const exact = rangeSum(hypergeometricTerms(100, 500, 1000, c), 40, 60, c);
      const moved = rangeSum(shifted(hypergeometricTerms(100, 500, 1000, c), shift), 40, 60, c);
      expect(Math.abs(moved - exact)).toBeLessThanOrEqual(1e-15);
    }
  });

  test('each term counts one step', () => {
    const c = counter();
    const terms = binomialTerms(20, 0.5, 0.5, c);
    const before = c.steps;
    rangeSum(terms, 10, 10, c);
    // One term, whose exact coefficient C(20, 10) counts 10 factors.
    expect(c.steps - before).toBe(1 + 10);
  });
});
