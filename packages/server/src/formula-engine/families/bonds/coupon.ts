/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Securities that pay periodic interest: the coupon dates and day counts (18.17.7.57 to
// 18.17.7.62), PRICE (18.17.7.257), YIELD (18.17.7.353), DURATION (18.17.7.101), MDURATION
// (18.17.7.208) and ACCRINT (18.17.7.2).
import type { StackValue } from '../../evaluate';
import { discountedPrincipal, periodYield, present, type Payments } from './solve';
import { basisOf, dayOf, frequencyOf, notCalculated, NUM, type Env, type Numbers } from './args';
import {
  coupons,
  dayCount,
  normalLength,
  periodDays,
  quasiDates,
  type Basis,
  type Coupons,
} from './daycount';

/** The coupon schedule of settlement (index 0), maturity (index 1), a frequency and a basis. */
interface Schedule extends Coupons {
  readonly s: number;
  readonly m: number;
  readonly frequency: number;
  readonly basis: Basis;
  /** A, E and DSC of 18.17.7.257. */
  readonly accrued: number;
  readonly period: number;
  readonly toNext: number;
}

function schedule(n: Numbers, frequencyAt: number, env: Env): Schedule | null {
  const s = dayOf(n[0], env.dates);
  const m = dayOf(n[1], env.dates);
  const frequency = frequencyOf(n[frequencyAt]);
  const basis = basisOf(n[frequencyAt + 1]);
  if (s === null || m === null || frequency === null || basis === null || s >= m) return null;
  const c = coupons(s, m, frequency, env.dates);
  const accrued = dayCount(c.previous, s, basis, env.dates);
  const period = periodDays(c, basis, frequency);
  // DSC is the days from settlement to the next coupon date by the basis (18.17.7.59, 18.17.7.257).
  const toNext = dayCount(s, c.next, basis, env.dates);
  return { ...c, s, m, frequency, basis, accrued, period, toNext };
}

/** One of the coupon functions, which read only the schedule. */
export function couponValue(pick: (c: Schedule) => number) {
  return (n: Numbers, env: Env): number | StackValue => {
    const c = schedule(n, 2, env);
    return c ? pick(c) : NUM;
  };
}

export const COUPON_PICKS = {
  COUPDAYBS: (c: Schedule) => c.accrued,
  COUPDAYS: (c: Schedule) => c.period,
  COUPDAYSNC: (c: Schedule) => c.toNext,
  COUPNCD: (c: Schedule) => c.next,
  COUPNUM: (c: Schedule) => c.count,
  COUPPCD: (c: Schedule) => c.previous,
} as const;

/** The payments after settlement. 18.17.7.257 counts N coupons, the first DSC / E periods away. */
function payments(c: Schedule, rate: number, redemption: number): Payments {
  const coupon = (100 * rate) / c.frequency;
  return { first: coupon, coupon, redemption, count: c.count, offset: c.toNext / c.period };
}

/** The interest that settlement adds to a price: 100 x rate / frequency x A / E (18.17.7.257). */
const accruedInterest = (c: Schedule, rate: number) =>
  ((100 * rate) / c.frequency) * (c.accrued / c.period);

/** PRICE (18.17.7.257). */
export function price(n: Numbers, env: Env): number | StackValue {
  const c = schedule(n, 5, env);
  const rate = n[2]!;
  const yld = n[3]!;
  const redemption = n[4]!;
  if (!c || rate < 0 || yld < 0 || redemption <= 0) return NUM;
  const perPeriod = yld / c.frequency;
  const p = payments(c, rate, redemption);
  env.counter.step(1);
  if (rate === 0) return discountedPrincipal(redemption, perPeriod, p.count - 1 + p.offset);
  const x = Math.log1p(perPeriod);
  const { body, time } = present(p, x);
  return body * Math.exp(-time * x) - accruedInterest(c, rate);
}

/**
 * YIELD (18.17.7.353): the formula of the subclause for one coupon period or less, else the root of
 * PRICE by Newton steps. The formula discounts at simple interest, and PRICE compounds. So
 * with one coupon left, YIELD does not return the yield that gave the price. A price above
 * the sum of the payments has a negative yield. It is a value: the subclause lists no error for it.
 * A yield that does not settle above -frequency is not calculated.
 */
export function yieldOf(n: Numbers, env: Env): number | StackValue {
  const c = schedule(n, 5, env);
  const rate = n[2]!;
  const pr = n[3]!;
  const redemption = n[4]!;
  if (!c || rate < 0 || pr <= 0 || redemption <= 0) return NUM;
  const f = c.frequency;
  if (c.count <= 1) {
    const a = c.accrued / c.period;
    // DSR: the days from settlement to redemption, which is the next coupon date here.
    const dsr = c.toNext;
    // A 30/360 basis counts no day from day 30 to day 31. The subclause lists no error for it.
    if (dsr === 0) return notCalculated('YIELD');
    const paid = pr / 100 + (a * rate) / f;
    return ((redemption / 100 + rate / f - paid) / paid) * ((f * c.period) / dsr);
  }
  const root = periodYield(payments(c, rate, redemption), pr + accruedInterest(c, rate), env);
  return root === null ? notCalculated('YIELD') : f * root;
}

/** The Macaulay duration of 18.17.7.101 in years: the mean discounted time of the payments. */
function durationOf(c: Schedule, coupon: number, yld: number, env: Env): number {
  env.counter.step(1);
  return present(payments(c, coupon, 100), Math.log1p(yld / c.frequency)).mean / c.frequency;
}

function durationArgs(n: Numbers, env: Env) {
  const c = schedule(n, 4, env);
  const coupon = n[2]!;
  const yld = n[3]!;
  return !c || coupon < 0 || yld < 0 ? null : { c, coupon, yld };
}

/** DURATION (18.17.7.101). */
export function duration(n: Numbers, env: Env): number | StackValue {
  const d = durationArgs(n, env);
  return d ? durationOf(d.c, d.coupon, d.yld, env) : NUM;
}

/** MDURATION (18.17.7.208): DURATION / (1 + yld / frequency). */
export function mduration(n: Numbers, env: Env): number | StackValue {
  const d = durationArgs(n, env);
  return d ? durationOf(d.c, d.coupon, d.yld, env) / (1 + d.yld / d.c.frequency) : NUM;
}

/**
 * ACCRINT (18.17.7.2): par x rate / frequency x the sum of A / NL over the quasi-coupon periods
 * from issue to settlement, on the schedule of the first interest date.
 */
export function accrint(n: Numbers, env: Env): number | StackValue {
  const issue = dayOf(n[0], env.dates);
  const first = dayOf(n[1], env.dates);
  const s = dayOf(n[2], env.dates);
  const rate = n[3]!;
  const par = n[4] ?? 1000;
  const frequency = frequencyOf(n[5]);
  const basis = basisOf(n[6]);
  if (issue === null || first === null || s === null || frequency === null || basis === null)
    return NUM;
  if (issue >= s || rate <= 0 || par <= 0) return NUM;
  // The quasi-coupon periods of the schedule of the first interest date, from issue to settlement.
  const q = quasiDates(first, frequency, env.dates);
  const k0 = q.indexAt(issue);
  const k1 = q.indexAt(s);
  env.counter.step(k1 - k0 + 1);
  let sum = 0;
  for (let k = k0; k <= k1; k += 1) {
    const start = q.at(k);
    const end = q.at(k + 1);
    const from = Math.max(start, issue);
    const to = Math.min(end, s);
    if (to <= from) continue;
    const nl = normalLength(start, end, basis, frequency, env.dates, env.counter);
    if (nl === null) return notCalculated('ACCRINT');
    sum += dayCount(from, to, basis, env.dates, true) / nl;
  }
  return ((par * rate) / frequency) * sum;
}
