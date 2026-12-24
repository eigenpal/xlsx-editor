/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The binomial calls of the extra discrete family (server-workbook-calculation task 4.4), by the
// signatures of `profile.ts`:
//
// - BINOM.DIST: BINOMDIST (ECMA-376 Part 1, 18.17.7.32), with the kernels and the rules of the
//   discrete family (`discrete/counts.ts`): the counts truncate toward zero, each condition of
//   the subclause is #NUM!, and a cumulative call with more than 2^53 - 1 trials is not
//   calculated.
// - BINOM.INV: CRITBINOM (18.17.7.64), with the same kernels and rules: trials with a fraction,
//   or above 2^53 - 1, are not calculated.
// - BINOM.DIST.RANGE: the sum of the masses b(k; trials, p) for k from number-s to number-s2
//   (`sums.ts`). number-s2 is number-s when it is omitted, so the call is the mass of
//   BINOMDIST. The counts truncate toward zero, as those of BINOMDIST do. Each condition of the
//   signature is #NUM!. More than 2^53 - 1 trials are not calculated, as for a cumulative
//   BINOMDIST. The whole support, 0 to trials, is 1 by the binomial theorem, with no sum; any
//   other sum that rounds above 1 is 1.
//
// Each argument converts by `discreteEntry` (design D3): an unsupported argument stops first,
// then the leftmost error, before any conversion.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { NUM, discreteEntry, notCalculated, wholes, type ArgumentType } from '../discrete/args';
import { binomialInverse } from '../discrete/inverse';
import { MAX_COUNT, binomialMass, binomialTails } from '../discrete/kernels';
import { binomialTerms, rangeSum } from './sums';

export const binomDist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'flag'], (values, context) => {
    const [xs, ns, p, cumulative] = values as [number, number, number, boolean];
    if (p < 0 || p > 1) return NUM;
    const counts = wholes([xs, ns] as const);
    if (!counts) return notCalculated('BINOM.DIST');
    const [x, n] = counts;
    if (x < 0 || x > n) return NUM;
    const q = 1 - p;
    if (!cumulative) return numberResult(binomialMass(x, n, p, q, context.counter));
    if (n > MAX_COUNT) return notCalculated('BINOM.DIST');
    return numberResult(binomialTails(x, n, p, q, context.counter).lower);
  });

export const binomInv = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number'], (values, context) => {
    const [n, p, alpha] = values as [number, number, number];
    if (n < 0 || p < 0 || p > 1 || alpha < 0 || alpha > 1) return NUM;
    if (!Number.isInteger(n) || n > MAX_COUNT) return notCalculated('BINOM.INV');
    const x = binomialInverse(n, p, alpha, context.counter);
    return x === undefined ? notCalculated('BINOM.INV') : numberResult(x);
  });

const RANGE_TYPES: readonly ArgumentType[] = ['number', 'number', 'number', 'number'];

/** BINOM.DIST.RANGE with three or four arguments. */
export function binomDistRange(): FunctionEntry {
  const range = (count: number) =>
    discreteEntry(RANGE_TYPES.slice(0, count), (values, context) => {
      const [ns, p, ls, hs = ls] = values as [number, number, number, number?];
      if (p < 0 || p > 1) return NUM;
      const counts = wholes([ns, ls, hs!] as const);
      if (!counts) return notCalculated('BINOM.DIST.RANGE');
      const [n, low, high] = counts;
      if (low < 0 || low > high || high > n) return NUM;
      if (n > MAX_COUNT) return notCalculated('BINOM.DIST.RANGE');
      const q = 1 - p;
      if (p === 0) return numberResult(low === 0 ? 1 : 0);
      if (q === 0) return numberResult(high === n ? 1 : 0);
      if (low === 0 && high === n) return numberResult(1);
      const sum = rangeSum(binomialTerms(n, p, q, context.counter), low, high, context.counter);
      return numberResult(Math.min(sum, 1));
    });
  const three = range(3);
  const four = range(4);
  return {
    min: 3,
    max: 4,
    kind: four.kind,
    start: (count, context) => (count === 3 ? three : four).start(count, context),
  };
}
