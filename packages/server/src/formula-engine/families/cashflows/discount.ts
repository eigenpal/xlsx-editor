/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Net present values and dated returns, ECMA-376 Part 1, 18.17.7.236,
// 18.17.7.349 and 18.17.7.350. Group amounts before rounding. A stop
// applies to the entire result when a factor has no finite representation.
import { coefficient, rounded } from '../reductions/binary';

// ECMA-376 Part 1, 18.17.7.216. For a ratio outside the finite
// range, sum each side in logarithms and take the root before conversion.
function addLog(a: number, b: number) {
  return Math.max(a, b) + Math.log1p(Math.exp(-Math.abs(a - b)));
}

export function reinvestedReturn(values: readonly number[], finance: number, reinvest: number) {
  let inflow = -Infinity,
    outflow = -Infinity;
  const f = Math.log1p(finance),
    r = Math.log1p(reinvest);
  const periods = values.length - 1;
  for (let i = 0; i < values.length; i++) {
    const x = values[i]!;
    if (x > 0) inflow = addLog(inflow, Math.log(x) + (periods - i) * r);
    if (x < 0) outflow = addLog(outflow, Math.log(-x) - i * f);
  }
  return Math.expm1((inflow - outflow) / periods);
}

export class DiscountedSum {
  private sum = 0n;
  private invalid = false;
  // The coefficient of the amount has one binary scale. The factor has four.
  add(amount: bigint, exponent: number) {
    if (!amount || exponent < -2800) return;
    if (exponent > 2800 || !Number.isFinite(exponent)) {
      this.invalid = true;
      return;
    }
    if (Math.abs(exponent) < 680) this.addFactor(amount, Math.exp(exponent));
    else this.sum += amount * coefficient(Math.exp(exponent / 4)) ** 4n;
  }
  addFactor(amount: bigint, factor: number) {
    if (!Number.isFinite(factor)) {
      this.invalid = true;
      return;
    }
    this.sum += (amount * coefficient(factor)) << 3222n;
  }
  value() {
    return this.invalid ? NaN : rounded(this.sum, 1n, 5370);
  }
}
