/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.49, 18.17.7.63, 18.17.7.126, 18.17.7.170,
// 18.17.7.247, 18.17.7.283, 18.17.7.294 and 18.17.7.303.
// Measure each observation in units of 2^-1074. Keep the sums, squares and
// cross product exact. A centered sum of products has a common divisor n.
// Round only the requested result, even when a fitted coefficient overflows.
//
// A line of decimals is often not exact in doubles: the residual of 2.1, 4.2 and 6.3 is not 0
// but near 1E-32, and the F statistic is then very large. An exact line has no F statistic
// (18.17.7.195 divides by the residual), so `statistics` gives none.
import type { RunCounter } from '../../engine-limits';
import { bitsOf, roundingSteps, twosOf } from '../matrix/weights';
import { coefficient, deviation, ratio, rounded } from '../reductions/binary';
import type { Pairs } from './values';

export function fit({ xs, ys }: Pairs, counter: RunCounter, constant = true) {
  const n = BigInt(xs.length);
  let xSum = 0n,
    ySum = 0n,
    xx = 0n,
    xy = 0n,
    yy = 0n;
  // One step for each product of a pair.
  counter.step(xs.length * (constant ? 3 : 2));
  for (let i = 0; i < xs.length; i++) {
    const x = coefficient(xs[i]!);
    const y = coefficient(ys[i]!);
    xx += x * x;
    xy += x * y;
    if (constant) {
      xSum += x;
      ySum += y;
      yy += y * y;
    }
  }
  // A fit through the origin uses uncentered products and a zero intercept.
  const scale = constant ? n : 1n;
  const dx = scale * xx - xSum * xSum;
  const dy = scale * yy - ySum * ySum;
  const cross = scale * xy - xSum * ySum;
  const interceptNumerator = ySum * dx - xSum * cross;
  const divisor = scale * dx;
  // Take out a common power of two: it is most of each integer for ordinary numbers.
  const line = [interceptNumerator, scale * cross, divisor] as const;
  const common = line.reduce((all, n) => all | (n < 0n ? -n : n), 0n);
  const shift = common === 0n ? 0n : BigInt(twosOf(common));
  const [start, rise, run] = line.map((n) => n >> shift) as [bigint, bigint, bigint];
  /** The steps of one prediction. The caller counts them first. */
  const predictSteps = roundingSteps(bitsOf(run));
  const predict = (x: number) => rounded(start + coefficient(x) * rise, run);
  const covariance = (lost: 0 | 1) => rounded(cross, n * (n - BigInt(lost)), 2148);
  const slope = () => ratio(cross, dx);
  const intercept = () => rounded(interceptNumerator, divisor);
  const explained = cross * cross;
  const total = dx * dy;
  const residual = total - explained;
  const df = n - 2n;
  const r2 = () => ratio(explained, total);
  const correlation = () => (cross < 0n ? -1 : 1) * deviation(explained << 2148n, total);
  const standardError = () => deviation(residual, divisor * df);
  function statistics() {
    if (!constant || df <= 0n || residual === 0n) return undefined;
    const slopeError = deviation(residual << 2148n, dx * dx * df);
    const interceptError = deviation(residual * (dx + xSum * xSum), divisor * divisor * df);
    return [
      slope(),
      intercept(),
      slopeError,
      interceptError,
      r2(),
      standardError(),
      ratio(explained * df, residual),
      Number(df),
      rounded(explained, divisor, 2148),
      rounded(residual, divisor, 2148),
    ];
  }
  return {
    flatX: dx === 0n,
    flatY: dy === 0n,
    predict,
    predictSteps,
    covariance,
    slope,
    intercept,
    r2,
    correlation,
    standardError,
    statistics,
  };
}
export type Fit = ReturnType<typeof fit>;
