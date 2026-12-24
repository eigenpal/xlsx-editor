/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The numerical kernels of the discrete family. Each expected number comes from 60-digit
// decimals or exact integers.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { deviance, exactCombin, stirlingError } from '../kernels';
import { near } from './harness';

const counter = () => new RunCounter(resolveEngineLimits());
const close = (got: number, expected: number, relative: number) =>
  expect(Math.abs(got - expected)).toBeLessThanOrEqual(relative * Math.abs(expected));

describe('the kernels', () => {
  test('δ(k) from the exact factorials and from the series', () => {
    // From the factorials, δ(k) is a difference of numbers near ln k!: its absolute error, which
    // is the relative error that it gives a mass, stays below 10⁻¹⁴.
    const absolute = (got: number, expected: number) =>
      expect(Math.abs(got - expected)).toBeLessThanOrEqual(1e-14);
    absolute(stirlingError(1), 0.081061466795327261);
    absolute(stirlingError(10), 0.0083305634333628708);
    absolute(stirlingError(15), 0.0055547335519628011);
    close(stirlingError(16), 0.0052076559196096404, 1e-15);
    close(stirlingError(100), 0.00083333055563491467, 1e-15);
    close(stirlingError(100000), 8.3333333333055559e-7, 1e-15);
  });

  test('D(x, m) from the series near m and from logarithms elsewhere', () => {
    close(deviance(100, 100.5, counter()), 0.0012458488960926388, 1e-14);
    close(deviance(1000, 1000 + 2 ** -20, counter()), 4.5474735059734355e-16, 1e-14);
    close(deviance(3, 10, counter()), 3.3880815870221919, 1e-15);
    expect(deviance(0, 2.5, counter())).toBe(2.5);
  });

  test('an exact binomial coefficient, or none', () => {
    expect(exactCombin(50, 25, counter())).toBe(126410606437752);
    expect(exactCombin(60, 30, counter())).toBeUndefined();
    expect(exactCombin(5, 7, counter())).toBe(0);
    expect(exactCombin(1e15, 1, counter())).toBe(1e15);
    // At most 53 factors: C(n, k) doubles at least with each one.
    const c = counter();
    exactCombin(1e6, 500000, c);
    expect(c.steps).toBeLessThanOrEqual(53);
  });

  test('a mass whose product of powers leaves the normal doubles', () => {
    // C(10, 5) · 10⁻³⁰⁰ · (1 − 10⁻⁶⁰)⁵, read in logarithms.
    near('BINOMDIST(5,10,1E-60,FALSE)', 2.52e-298, 1e-13);
  });
});
