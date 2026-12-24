/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Discounted securities, securities that pay interest at maturity, and Treasury bills.
//
// A 30/360 basis counts no day from day 30 to day 31 of a month. DISC (18.17.7.91), INTRATE
// (18.17.7.171), YIELDDISC (18.17.7.354) and YIELDMAT (18.17.7.355) divide by that count. No
// subclause lists an error for it, and no measured case has one, so the call is not calculated.
import type { StackValue } from '../../evaluate';
import { basisOf, dayOf, notCalculated, NUM, type Env, type Numbers } from './args';
import { addMonths } from './calendar';
import { dayCount, yearDays, type Basis } from './daycount';

/** The settlement day, the maturity day and the basis, or #NUM! (settlement before maturity). */
function span(n: Numbers, basisAt: number, env: Env) {
  const s = dayOf(n[0], env.dates);
  const m = dayOf(n[1], env.dates);
  const basis = basisOf(n[basisAt]);
  if (s === null || m === null || basis === null || s >= m) return null;
  return {
    s,
    m,
    basis,
    days: dayCount(s, m, basis, env.dates),
    year: yearDays(s, m, basis, env.dates, env.counter),
  };
}

/** DISC (18.17.7.91): (redemption - pr) / redemption x B / DSM. */
export function disc(n: Numbers, env: Env): number | StackValue {
  const t = span(n, 4, env);
  const pr = n[2]!;
  const redemption = n[3]!;
  if (!t || pr <= 0 || redemption <= 0) return NUM;
  if (t.days === 0) return notCalculated('DISC');
  return ((redemption - pr) / redemption) * (t.year / t.days);
}

/** INTRATE (18.17.7.171): (redemption - investment) / investment x B / DIM. */
export function intrate(n: Numbers, env: Env): number | StackValue {
  const t = span(n, 4, env);
  const investment = n[2]!;
  const redemption = n[3]!;
  if (!t || investment <= 0 || redemption <= 0) return NUM;
  if (t.days === 0) return notCalculated('INTRATE');
  return ((redemption - investment) / investment) * (t.year / t.days);
}

/** PRICEDISC (18.17.7.258): redemption - discount x redemption x DSM / B. */
export function pricedisc(n: Numbers, env: Env): number | StackValue {
  const t = span(n, 4, env);
  const discount = n[2]!;
  const redemption = n[3]!;
  if (!t || discount <= 0 || redemption <= 0) return NUM;
  return redemption - discount * redemption * (t.days / t.year);
}

/** RECEIVED (18.17.7.271): investment / (1 - discount x DIM / B). */
export function received(n: Numbers, env: Env): number | StackValue {
  const t = span(n, 4, env);
  const investment = n[2]!;
  const discount = n[3]!;
  if (!t || investment <= 0 || discount <= 0) return NUM;
  return investment / (1 - discount * (t.days / t.year));
}

/** YIELDDISC (18.17.7.354): (redemption / pr - 1) x B / DSM. */
export function yielddisc(n: Numbers, env: Env): number | StackValue {
  const t = span(n, 4, env);
  const pr = n[2]!;
  const redemption = n[3]!;
  if (!t || pr <= 0 || redemption <= 0) return NUM;
  if (t.days === 0) return notCalculated('YIELDDISC');
  return (redemption / pr - 1) * (t.year / t.days);
}

/** The days of a security that pays interest at maturity: issue to settlement and to maturity. */
function atMaturity(n: Numbers, env: Env, issueFirst: boolean) {
  const t = span(n, 5, env);
  const issue = dayOf(n[2], env.dates);
  // 18.17.7.355 refuses issue on or after settlement; 18.17.7.259 has no such rule.
  if (!t || issue === null || (issueFirst && issue >= t.s)) return null;
  const basis: Basis = t.basis;
  return {
    ...t,
    // A is a count of days between issue and settlement. PRICEMAT also takes a settlement before
    // issue; the measured cases count the days between the two dates.
    accrued:
      issue <= t.s
        ? dayCount(issue, t.s, basis, env.dates)
        : dayCount(t.s, issue, basis, env.dates),
    issued: dayCount(issue, t.m, basis, env.dates),
  };
}

/** PRICEMAT (18.17.7.259). */
export function pricemat(n: Numbers, env: Env): number | StackValue {
  const t = atMaturity(n, env, false);
  const rate = n[3]!;
  const yld = n[4]!;
  if (!t || rate < 0 || yld < 0) return NUM;
  const b = t.year;
  return (
    (100 + (t.issued / b) * rate * 100) / (1 + (t.days / b) * yld) - (t.accrued / b) * rate * 100
  );
}

/** YIELDMAT (18.17.7.355): the yield that gives `pr` in the price of PRICEMAT. */
export function yieldmat(n: Numbers, env: Env): number | StackValue {
  const t = atMaturity(n, env, true);
  const rate = n[3]!;
  const pr = n[4]!;
  if (!t || rate < 0 || pr <= 0) return NUM;
  if (t.days === 0) return notCalculated('YIELDMAT');
  const b = t.year;
  const paid = pr / 100 + (t.accrued / b) * rate;
  return ((1 + (t.issued / b) * rate - paid) / paid) * (b / t.days);
}

/** ACCRINTM (18.17.7.3): par x rate x A / D, with par 1000 when it is empty or omitted. */
export function accrintm(n: Numbers, env: Env): number | StackValue {
  const issue = dayOf(n[0], env.dates);
  const s = dayOf(n[1], env.dates);
  const rate = n[2]!;
  const par = n[3] ?? 1000;
  const basis = basisOf(n[4]);
  if (issue === null || s === null || basis === null || issue >= s || rate <= 0 || par <= 0)
    return NUM;
  return (
    par *
    rate *
    (dayCount(issue, s, basis, env.dates) / yearDays(issue, s, basis, env.dates, env.counter))
  );
}

/** The settlement and maturity days of a Treasury bill, at most one year apart, or null. */
function bill(n: Numbers, env: Env) {
  const s = dayOf(n[0], env.dates);
  const m = dayOf(n[1], env.dates);
  if (s === null || m === null || s >= m) return null;
  // One year after settlement: the same day 12 months later, or the last day of a shorter month.
  const year = env.dates.serial(addMonths(env.dates.civil(s), 12, false));
  return m > year ? null : m - s;
}

/** TBILLPRICE (18.17.7.319): 100 x (1 - discount x DSM / 360). */
export function tbillprice(n: Numbers, env: Env): number | StackValue {
  const dsm = bill(n, env);
  const discount = n[2]!;
  if (dsm === null || discount <= 0) return NUM;
  return 100 * (1 - (discount * dsm) / 360);
}

/** TBILLYIELD (18.17.7.320): (100 - pr) / pr x 360 / DSM. */
export function tbillyield(n: Numbers, env: Env): number | StackValue {
  const dsm = bill(n, env);
  const pr = n[2]!;
  if (dsm === null || pr <= 0) return NUM;
  return ((100 - pr) / pr) * (360 / dsm);
}

/**
 * TBILLEQ (18.17.7.318): 365 x discount / (360 - discount x DSM). The subclause states no formula.
 * This one gives its example and the measured cases, all of at most 182 days. A longer bill has no
 * evidence, so it is not calculated.
 */
export function tbilleq(n: Numbers, env: Env): number | StackValue {
  const dsm = bill(n, env);
  const discount = n[2]!;
  if (dsm === null || discount <= 0) return NUM;
  if (dsm > 182) return notCalculated('TBILLEQ');
  return (365 * discount) / (360 - discount * dsm);
}
