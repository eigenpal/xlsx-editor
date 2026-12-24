/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The exponential and Weibull distributions of the discrete family (server task 4.4): EXPONDIST
// (ECMA-376 Part 1, 18.17.7.114) and WEIBULL (18.17.7.346).
//
// - EXPONDIST: f(x) = λe^(−λx) and F(x) = 1 − e^(−λx). x < 0 or λ ≤ 0 is `#NUM!`.
// - WEIBULL: F(x) = 1 − e^(−(x/β)^α) and f(x) = (α/β^α) x^(α−1) e^(−(x/β)^α). x < 0, α ≤ 0 or
//   β ≤ 0 is `#NUM!`. The density at 0 is α/β^α·0^(α−1): 0 for α > 1, 1/β for α = 1, and
//   unbounded for α < 1, which is no number: `#NUM!`, as every result that is not finite is
//   (design D3 of `workbook-formulas`).
// - Each F is computed as −(e^(−t) − 1) from a function that keeps the digits of a small t.
//   A density of WEIBULL is the product of its factors when each is a normal double, else the
//   exponential of the sum of their logarithms, so that no factor overflows before another one
//   cancels it.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionEntry } from '../../functions';
import { NUM, discreteEntry } from './args';

/** The smallest density that the product of its factors gives at full precision. */
const NORMAL = 2 ** -960;

/** (x/β)^k: from x/β when it is a positive double, else from x^k / β^k, else from ln(x/β). */
function zPower(x: number, beta: number, k: number, exact: boolean, lnZ: number): number {
  if (exact) return (x / beta) ** k;
  const quotient = x ** k / beta ** k;
  return Number.isFinite(quotient) && quotient > 0 ? quotient : Math.exp(k * lnZ);
}

const expondist = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'flag'], (values) => {
    const [x, lambda, cumulative] = values as [number, number, boolean];
    if (x < 0 || lambda <= 0) return NUM;
    const t = lambda * x;
    return numberResult(cumulative ? -Math.expm1(-t) : lambda * Math.exp(-t));
  });

const weibull = (): FunctionEntry =>
  discreteEntry(['number', 'number', 'number', 'flag'], (values) => {
    const [x, alpha, beta, cumulative] = values as [number, number, number, boolean];
    if (x < 0 || alpha <= 0 || beta <= 0) return NUM;
    if (x === 0) {
      if (cumulative) return numberResult(0);
      if (alpha < 1) return NUM;
      return numberResult(alpha === 1 ? 1 / beta : 0);
    }
    // x/β can pass the largest double, or fall below the smallest one: then it is read as a
    // logarithm, and so is a density whose factors leave the normal doubles.
    const z = x / beta;
    const exact = Number.isFinite(z) && z > 0;
    const lnZ = exact ? Math.log(z) : Math.log(x) - Math.log(beta);
    const t = zPower(x, beta, alpha, exact, lnZ);
    if (cumulative) return numberResult(-Math.expm1(-t));
    const power = zPower(x, beta, alpha - 1, exact, lnZ);
    const density = (alpha / beta) * power * Math.exp(-t);
    if (Number.isFinite(power) && power > 0 && Number.isFinite(density) && density >= NORMAL)
      return numberResult(density);
    return numberResult(Math.exp(Math.log(alpha) - Math.log(beta) + (alpha - 1) * lnZ - t));
  });

/** The continuous entries of the discrete family, by folded name. */
export function continuousEntries(): [string, FunctionEntry][] {
  return [
    ['EXPONDIST', expondist()],
    ['WEIBULL', weibull()],
  ];
}
