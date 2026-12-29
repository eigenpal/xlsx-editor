/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The payments of a security that pays level coupons, in closed form: ECMA-376 Part 1,
// 18.17.7.101 (DURATION), 18.17.7.241 (ODDFPRICE), 18.17.7.242 (ODDFYIELD), 18.17.7.257 (PRICE)
// and 18.17.7.353 (YIELD). The coupons are a geometric series, so the work of an
// evaluation does not depend on the count of coupons, which comes from the dates of a file.
import type { Env } from './args';
import { increasingRoot, logRatio } from '../cashflows/root';

// ECMA-376 Part 1, 18.17.7.241 and 18.17.7.257. Divide the
// principal in stages if the growth factor alone would overflow.
export function discountedPrincipal(face: number, perPeriod: number, periods: number) {
  const log = periods * Math.log1p(perPeriod);
  if (log > 1600) return 0;
  if (log < 680) return face * Math.exp(-log);
  const quarter = (1 + perPeriod) ** (-periods / 4);
  return face * quarter * quarter * quarter * quarter;
}

/** Coupon k, from 1 to `count`, is due `offset` + k - 1 periods after settlement. */
export interface Payments {
  /** The first coupon, which an odd first period can change. */
  readonly first: number;
  /** Each coupon after the first. */
  readonly coupon: number;
  /** The amount paid with the last coupon. */
  readonly redemption: number;
  readonly count: number;
  readonly offset: number;
}

/** 1 / (e^x - 1) - 1 / x, for x of at least 0. Near zero the two quotients cancel. */
function excess(x: number): number {
  if (x > 0.5) return 1 / Math.expm1(x) - 1 / x;
  const s = x * x;
  return (
    -0.5 +
    x *
      (1 / 12 +
        s *
          (-1 / 720 +
            s * (1 / 30240 + s * (-1 / 1209600 + s * (1 / 47900160 - (s * 691) / 1307674368000)))))
  );
}

/**
 * The sum of e^(-jx) for j from 0 to `n` - 1, and the mean of j with those terms as weights. x is
 * at least 0, so no term is above one.
 */
export function geometric(n: number, x: number): { sum: number; mean: number } {
  if (n <= 0) return { sum: 0, mean: 0 };
  if (x === 0) return { sum: n, mean: (n - 1) / 2 };
  return {
    sum: Math.expm1(-n * x) / Math.expm1(-x),
    mean: x > 0.5 ? 1 / Math.expm1(x) - n / Math.expm1(n * x) : excess(x) - n * excess(n * x),
  };
}

/**
 * The present value of the payments, as `body` times e^(-time * x), and their mean discounted
 * time in periods. x is the logarithm of one plus the yield of a period. Each count of
 * periods is measured from the payment with the largest factor.
 */
export function present(p: Payments, x: number) {
  const later = p.count - 1;
  const u = Math.abs(x);
  const level = geometric(later, u);
  const far = Math.exp(-later * u);
  if (x >= 0 && (p.first > 0 || p.coupon > 0)) {
    const step = Math.exp(-u);
    const coupons = p.coupon * step * level.sum;
    const last = p.redemption * far;
    const body = p.first + coupons + last;
    return {
      body,
      time: p.offset,
      mean: p.offset + (coupons * (1 + level.mean) + last * later) / body,
    };
  }
  const coupons = p.coupon * level.sum;
  const start = p.first * far;
  const body = p.redemption + coupons + start;
  const time = p.offset + later;
  return { body, time, mean: time - (coupons * level.mean + start * later) / body };
}

/**
 * The yield of a period at which the payments are worth `paid`, or null when no yield above -1
 * settles. The value of the payments falls from any amount to zero as the yield rises from -1, so
 * a price above their plain sum has a negative yield. No condition of 18.17.7.242 or 18.17.7.353
 * makes such a yield an error.
 */
export function periodYield(p: Payments, paid: number, env: Env): number | null {
  if (!(paid > 0) || !(p.redemption > 0) || p.first < 0 || p.coupon < 0) return null;
  const x = increasingRoot(
    (at) => {
      env.counter.step(1);
      const { body, time, mean } = present(p, at);
      return { value: time * at + logRatio(paid, body), slope: mean };
    },
    p.offset + p.count - 1
  );
  if (x === undefined) return null;
  const rate = Math.expm1(x);
  return rate > -1 && Number.isFinite(rate) ? rate : null;
}
