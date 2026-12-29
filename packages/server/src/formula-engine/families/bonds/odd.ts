/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Securities with an odd period: ODDLYIELD (18.17.7.244) and its inverse ODDLPRICE (18.17.7.243) for
// an odd last period, and ODDFPRICE (18.17.7.241) and ODDFYIELD (18.17.7.242) for a short first one.
import type { StackValue } from '../../evaluate';
import { basisOf, dayOf, frequencyOf, notCalculated, NUM, type Env, type Numbers } from './args';
import { dayCount, normalLength, quasiDates, type Basis } from './daycount';
import { discountedPrincipal, periodYield, present, type Payments } from './solve';

/** The sums of 18.17.7.244 over the quasi-coupon periods of the odd last period. */
interface OddLast {
  /** The sums of DC / NL, A / NL and DSC / NL. */
  readonly dc: number;
  readonly a: number;
  readonly dsc: number;
  readonly frequency: number;
}

/**
 * The quasi-coupon periods count forward from the last interest date, 12 / frequency months each,
 * up to the first one that ends on or after maturity. NL is the normal length of each period
 * (`normalLength`).
 */
function oddLast(n: Numbers, env: Env): OddLast | 'refused' | null {
  const s = dayOf(n[0], env.dates);
  const m = dayOf(n[1], env.dates);
  const last = dayOf(n[2], env.dates);
  const frequency = frequencyOf(n[6]);
  const basis = basisOf(n[7]);
  if (s === null || m === null || last === null || frequency === null || basis === null)
    return null;
  if (!(m > s && s > last)) return null;
  const q = quasiDates(last, frequency, env.dates);
  const periods = q.indexAt(m - 1) + 1;
  env.counter.step(periods);
  const count = (a: number, b: number) => (b > a ? dayCount(a, b, basis as Basis, env.dates) : 0);
  let dc = 0;
  let a = 0;
  let dsc = 0;
  for (let i = 0; i < periods; i += 1) {
    const start = q.at(i);
    const end = q.at(i + 1);
    const nl = normalLength(start, end, basis as Basis, frequency, env.dates, env.counter);
    if (nl === null) return 'refused';
    dc += count(start, Math.min(end, m)) / nl;
    a += count(start, Math.min(end, s)) / nl;
    dsc += count(Math.max(start, s), Math.min(end, m)) / nl;
  }
  return { dc, a, dsc, frequency };
}

/** ODDLPRICE (18.17.7.243): the price that gives `yld` in ODDLYIELD. */
export function oddlprice(n: Numbers, env: Env): number | StackValue {
  const o = oddLast(n, env);
  if (o === 'refused') return notCalculated('ODDLPRICE');
  const rate = n[3]!;
  const yld = n[4]!;
  const redemption = n[5]!;
  if (!o || rate < 0 || yld < 0 || redemption <= 0) return NUM;
  const c = (100 * rate) / o.frequency;
  return (redemption + o.dc * c) / (1 + (o.dsc * yld) / o.frequency) - o.a * c;
}

/** ODDLYIELD (18.17.7.244). */
export function oddlyield(n: Numbers, env: Env): number | StackValue {
  const o = oddLast(n, env);
  if (o === 'refused') return notCalculated('ODDLYIELD');
  const rate = n[3]!;
  const pr = n[4]!;
  const redemption = n[5]!;
  if (!o || rate < 0 || pr <= 0) return NUM;
  // A 30/360 basis can count no day to maturity. The subclause lists no error for it.
  if (o.dsc === 0) return notCalculated('ODDLYIELD');
  const c = (100 * rate) / o.frequency;
  const paid = pr + o.a * c;
  return ((redemption + o.dc * c - paid) / paid) * (o.frequency / o.dsc);
}

/** The terms of 18.17.7.241 for an odd short first period, or a refusal. */
interface OddFirst {
  readonly a: number;
  readonly dfc: number;
  readonly dsc: number;
  readonly e: number;
  readonly count: number;
  readonly frequency: number;
}

/**
 * The odd short first period of ODDFPRICE and ODDFYIELD: the issue date falls in the regular period
 * that ends on the first coupon date. A is the days from issue to settlement, DFC from issue to the
 * first coupon, DSC from settlement to the first coupon, E the days of the regular period, and N
 * the coupons from the first coupon to maturity. A long first period has no example and no
 * measured case, so it is not calculated.
 */
function oddFirst(n: Numbers, env: Env): OddFirst | 'refused' | null {
  const s = dayOf(n[0], env.dates);
  const m = dayOf(n[1], env.dates);
  const issue = dayOf(n[2], env.dates);
  const first = dayOf(n[3], env.dates);
  const frequency = frequencyOf(n[7]);
  const basis = basisOf(n[8]);
  if (s === null || m === null || issue === null || first === null) return null;
  if (frequency === null || basis === null || !(m > first && first > s && s > issue)) return null;
  const q = quasiDates(first, frequency, env.dates);
  const start = q.at(-1);
  if (issue < start) return 'refused';
  const toMaturity = quasiDates(m, frequency, env.dates);
  // The coupons after settlement: the first coupon, then each coupon date up to maturity.
  const count = -toMaturity.indexAt(first) + 1;
  const days = (a: number, b: number) => dayCount(a, b, basis as Basis, env.dates);
  const e = basis === 1 ? first - start : (basis === 3 ? 365 : 360) / frequency;
  return { a: days(issue, s), dfc: days(issue, first), dsc: days(s, first), e, count, frequency };
}

/** The payments after settlement: a first coupon of DFC / E, then a full coupon in each period. */
function oddPayments(o: OddFirst, rate: number, redemption: number): Payments {
  const coupon = (100 * rate) / o.frequency;
  return {
    first: coupon * (o.dfc / o.e),
    coupon,
    redemption,
    count: o.count,
    offset: o.dsc / o.e,
  };
}

/** The interest since the issue date: 100 x rate / frequency x A / E (18.17.7.241). */
const oddAccrued = (o: OddFirst, rate: number) => ((100 * rate) / o.frequency) * (o.a / o.e);

/** ODDFPRICE (18.17.7.241), for an odd short first period. */
export function oddfprice(n: Numbers, env: Env): number | StackValue {
  const o = oddFirst(n, env);
  if (o === 'refused') return notCalculated('ODDFPRICE');
  const rate = n[4]!;
  const yld = n[5]!;
  const redemption = n[6]!;
  if (!o || rate < 0 || yld < 0 || redemption <= 0) return NUM;
  const perPeriod = yld / o.frequency;
  const p = oddPayments(o, rate, redemption);
  env.counter.step(1);
  if (rate === 0) return discountedPrincipal(redemption, perPeriod, p.count - 1 + p.offset);
  const x = Math.log1p(perPeriod);
  const { body, time } = present(p, x);
  return body * Math.exp(-time * x) - oddAccrued(o, rate);
}

/**
 * ODDFYIELD (18.17.7.242): the yield that gives `pr` in ODDFPRICE, by Newton steps. The subclause
 * lists no error for a price that needs a negative yield, so that yield is a value. It also
 * lists none for a redemption of zero or less, or for a price and an accrued interest of zero. No
 * evidence gives a value there, so the call is not calculated.
 */
export function oddfyield(n: Numbers, env: Env): number | StackValue {
  const o = oddFirst(n, env);
  if (o === 'refused') return notCalculated('ODDFYIELD');
  const rate = n[4]!;
  const pr = n[5]!;
  const redemption = n[6]!;
  if (!o || rate < 0 || pr < 0) return NUM;
  const root = periodYield(oddPayments(o, rate, redemption), pr + oddAccrued(o, rate), env);
  return root === null ? notCalculated('ODDFYIELD') : o.frequency * root;
}
