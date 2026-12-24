/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The count distributions of the discrete family (server task 4.4): BINOMDIST (ECMA-376 Part 1,
// 18.17.7.32), CRITBINOM (18.17.7.64), HYPGEOMDIST (18.17.7.146), NEGBINOMDIST (18.17.7.225)
// and POISSON (18.17.7.254).
//
// - Each count that its subclause states "truncated to integer" truncates toward zero, when its
//   integer part is definite (`wholes`). Each condition of the subclause gives `#NUM!`, as the
//   subclause states it, also where the distribution has a value (`HYPGEOMDIST` with
//   population-successes 0).
// - The number-trials of CRITBINOM is not stated as truncated: a number-trials with a fraction
//   is not calculated.
// - CRITBINOM is `inverse.ts`. It is not calculated when the digits of its arguments do not
//   decide whether a cumulative value reaches alpha.
// - A cumulative sum or an inverse counts in steps of one, so a count above 2⁵³ − 1 in such a
//   call is not calculated. A mass has no such limit.
// - The negative binomial mass is C(x + r − 1, r − 1) p^r q^x = r / (x + r) · b(r; x + r, p),
//   and the hypergeometric mass is b(x; M, p) b(n − x; N − M, p) / b(n; N, p) for any p; with
//   p = n/N no factor underflows before the others. Both read exact binomial coefficients when
//   these are exact doubles (`kernels.ts`).
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { integerPart } from '../integer-part';
import { NUM, discreteEntry, notCalculated, wholes } from './args';
import { binomialInverse } from './inverse';
import {
  MAX_COUNT,
  binomialMass,
  binomialTails,
  exactCombin,
  poissonMass,
  poissonTails,
} from './kernels';

const binomdist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'flag'], (values, context) => {
    const [xs, ns, p, cumulative] = values as [number, number, number, boolean];
    if (p < 0 || p > 1) return NUM;
    const counts = wholes([xs, ns] as const);
    if (!counts) return notCalculated('BINOMDIST');
    const [x, n] = counts;
    if (x < 0 || x > n) return NUM;
    const q = 1 - p;
    if (!cumulative) return numberResult(binomialMass(x, n, p, q, context.counter));
    if (n > MAX_COUNT) return notCalculated('BINOMDIST');
    return numberResult(binomialTails(x, n, p, q, context.counter).lower);
  });

const critbinom = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number'], (values, context) => {
    const [n, p, alpha] = values as [number, number, number];
    if (n < 0 || p < 0 || p > 1 || alpha < 0 || alpha > 1) return NUM;
    if (!Number.isInteger(n) || n > MAX_COUNT) return notCalculated('CRITBINOM');
    const x = binomialInverse(n, p, alpha, context.counter);
    return x === undefined ? notCalculated('CRITBINOM') : numberResult(x);
  });

const hypgeomdist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'number'], (values, context) => {
    const counts = wholes(values as [number, number, number, number]);
    if (!counts) return notCalculated('HYPGEOMDIST');
    const [x, n, m, total] = counts;
    if (x < 0 || x > Math.min(n, m) || x < Math.max(0, n - total + m)) return NUM;
    if (n <= 0 || n > total || m <= 0 || m > total || total <= 0) return NUM;
    const counter = context.counter;
    const a = exactCombin(m, x, counter);
    const b = a === undefined ? undefined : exactCombin(total - m, n - x, counter);
    const c = b === undefined ? undefined : exactCombin(total, n, counter);
    if (a !== undefined && b !== undefined && c !== undefined) return numberResult((a * b) / c);
    const p = n / total;
    const q = (total - n) / total;
    return numberResult(
      (binomialMass(x, m, p, q, counter) * binomialMass(n - x, total - m, p, q, counter)) /
        binomialMass(n, total, p, q, counter)
    );
  });

const negbinomdist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number'], (values, context) => {
    const [xs, rs, p] = values as [number, number, number];
    if (p <= 0 || p >= 1) return NUM;
    const counts = wholes([xs, rs] as const);
    if (!counts) return notCalculated('NEGBINOMDIST');
    const [x, r] = counts;
    if (x < 0 || r < 1) return NUM;
    const mass = binomialMass(r, x + r, p, 1 - p, context.counter);
    return numberResult((r / (x + r)) * mass);
  });

const poisson = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'flag'], (values, context) => {
    const [xs, mean, cumulative] = values as [number, number, boolean];
    if (mean <= 0) return NUM;
    const x = integerPart(xs);
    if (x === undefined) return notCalculated('POISSON');
    if (x < 0) return NUM;
    if (!cumulative) return numberResult(poissonMass(x, mean, context.counter));
    if (x > MAX_COUNT) return notCalculated('POISSON');
    return numberResult(poissonTails(x, mean, context.counter).lower);
  });

/** The count entries of the discrete family, by folded name. */
export function countEntries(): [string, FunctionEntry][] {
  return [
    ['BINOMDIST', binomdist()],
    ['CRITBINOM', critbinom()],
    ['HYPGEOMDIST', hypgeomdist()],
    ['NEGBINOMDIST', negbinomdist()],
    ['POISSON', poisson()],
  ];
}
