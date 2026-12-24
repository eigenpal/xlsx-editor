/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The hypergeometric, negative binomial and Poisson calls of the extra discrete family
// (server-workbook-calculation task 4.4), by the signatures of `profile.ts`:
//
// - HYPGEOM.DIST: HYPGEOMDIST (ECMA-376 Part 1, 18.17.7.146) when cumulative is FALSE, with
//   its truncations and each of its conditions as #NUM!, as the discrete family reads them
//   (`discrete/counts.ts`). When cumulative is TRUE, the sum of the masses from the least count
//   of the support, max(0, n - N + M), to x (`sums.ts`): below the mode that sum itself, and
//   from the mode up 1 minus the sum of the masses above x, so neither reads a difference of two
//   numbers near 1. x at the top of the support, min(n, M), gives 1. A cumulative call with a
//   population above 2^53 - 1 is not calculated.
// - NEGBINOM.DIST: NEGBINOMDIST (18.17.7.225) when cumulative is FALSE, with its truncations
//   and conditions. When TRUE, the sum of its masses for 0 to x failures: x or fewer failures
//   before the r-th success is r or more successes in the first x + r trials, the upper binomial
//   tail P(Y > r - 1) for Y of x + r trials (`discrete/kernels.ts`). A cumulative call with
//   x + r above 2^53 - 1 is not calculated.
// - POISSON.DIST: POISSON (18.17.7.254), with the kernels and rules of the discrete family.
//
// Each argument converts by `discreteEntry` (design D3).
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { integerPart } from '../integer-part';
import { NUM, discreteEntry, notCalculated, wholes } from '../discrete/args';
import {
  MAX_COUNT,
  binomialMass,
  binomialTails,
  poissonMass,
  poissonTails,
} from '../discrete/kernels';
import { hypergeometricMass, hypergeometricTerms, rangeSum } from './sums';

export const hypgeomDist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'number', 'flag'], (values, context) => {
    const counts = wholes(values.slice(0, 4) as [number, number, number, number]);
    if (!counts) return notCalculated('HYPGEOM.DIST');
    const [x, n, m, total] = counts;
    const cumulative = values[4] as boolean;
    const least = Math.max(0, n - total + m);
    if (x < 0 || x > Math.min(n, m) || x < least) return NUM;
    if (n <= 0 || n > total || m <= 0 || m > total || total <= 0) return NUM;
    const counter = context.counter;
    if (!cumulative) return numberResult(hypergeometricMass(x, n, m, total, counter));
    if (total > MAX_COUNT) return notCalculated('HYPGEOM.DIST');
    const top = Math.min(n, m);
    if (x === top) return numberResult(1);
    const terms = hypergeometricTerms(n, m, total, counter);
    // Each side leaves out the mass at the mode, so neither sum reaches 1.
    if (x < terms.mode) return numberResult(rangeSum(terms, least, x, counter));
    return numberResult(1 - rangeSum(terms, x + 1, top, counter));
  });

export const negbinomDist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'flag'], (values, context) => {
    const [xs, rs, p, cumulative] = values as [number, number, number, boolean];
    if (p <= 0 || p >= 1) return NUM;
    const counts = wholes([xs, rs] as const);
    if (!counts) return notCalculated('NEGBINOM.DIST');
    const [x, r] = counts;
    if (x < 0 || r < 1) return NUM;
    const q = 1 - p;
    if (!cumulative) {
      const mass = binomialMass(r, x + r, p, q, context.counter);
      return numberResult((r / (x + r)) * mass);
    }
    if (x + r > MAX_COUNT) return notCalculated('NEGBINOM.DIST');
    return numberResult(binomialTails(r - 1, x + r, p, q, context.counter).upper);
  });

export const poissonDist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'flag'], (values, context) => {
    const [xs, mean, cumulative] = values as [number, number, boolean];
    if (mean <= 0) return NUM;
    const x = integerPart(xs);
    if (x === undefined) return notCalculated('POISSON.DIST');
    if (x < 0) return NUM;
    if (!cumulative) return numberResult(poissonMass(x, mean, context.counter));
    if (x > MAX_COUNT) return notCalculated('POISSON.DIST');
    return numberResult(poissonTails(x, mean, context.counter).lower);
  });
