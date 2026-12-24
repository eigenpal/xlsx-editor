/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The depreciation functions of the cash flow family: DB (ECMA-376 Part 1, 18.17.7.80), DDB
// (18.17.7.83), SLN (18.17.7.293), SYD (18.17.7.314) and VDB (18.17.7.342).
//
// The subclauses define each period from the sum of the periods before it. A declining balance
// keeps a fixed ratio, so each book value has a closed form, and a period count from a file is
// never a loop bound.
//
// - DB: rate = 1 - (salvage/cost)^(1/life), rounded to three decimal places. The first period is
//   cost*rate*month/12, period p up to life is (cost - prior)*rate, and the last period, life+1,
//   is (cost - prior)*rate*(12-month)/12. Negative arguments give #NUM! (subclause). A month
//   outside 1-12 gives #NUM! in the subclause but #VALUE! in the record, and an empty month gives
//   #VALUE! in the record where the subclause gives 12: open. Where the subclause is silent, the
//   record gives #VALUE! for life 0, period 0 and a cost below the salvage. A period after life+1,
//   a period, a life or a month that is not whole, and a cost of 0 have no evidence: open.
// - DDB: min((cost - prior)*factor/life, cost - salvage - prior). A negative salvage gives #NUM!
//   (subclause). Life, period or factor at most 0 give #NUM! in the subclause but #VALUE! in the
//   record: open. The clause "cost life <= 0" is unclear, and a cost of 0 gives #VALUE! in the
//   record: open. The record gives #VALUE! for a cost below the salvage and a period after life.
//   A period that is not whole has no evidence: open.
// - VDB: the sum of the DDB periods start+1 to end. The subclause gives #NUM! for every
//   non-positive argument, yet its own examples use start 0 and allow salvage 0, so those two
//   follow the examples. Its clause "cost is greater than salvage, zero is returned" contradicts
//   the examples, and the record gives #VALUE! for a cost below the salvage: open. The record
//   gives #VALUE! where the subclause gives #NUM! for start after end, end after life, end 0,
//   cost 0, life 0 and factor 0 (an empty factor too): open. The subclause does not define the
//   straight-line value of the switch, so a range where a switch can change the result is open,
//   by either reading: the remaining book value over the remaining life, or (cost - salvage)/life.
//   Partial periods have no evidence: open.
// - SLN: (cost - salvage)/life; life 0 gives #DIV/0! (the record).
// - SYD: the formula of the subclause with no range check (the record: per 0 and per after life
//   give values); life 0 gives #NUM! (the record).
import { roundHalfAway } from '../../functions/math';
import { eitherError, open, whole, type Calc } from './calc';

type Args = readonly (number | null)[];

/** DB(cost, salvage, life, period, [month]). `count` is the count of arguments. */
export function db([cost, salvage, life, period, month]: Args, count: number): Calc {
  if (count === 5 && month === null) return open('month');
  const m = month ?? 12;
  if (!whole(m) || m < 1 || m > 12) return open('month');
  const c = cost!;
  const s = salvage!;
  const l = life!;
  const p = period!;
  const negative = c < 0 || s < 0 || l < 0 || p < 0 ? '#NUM!' : undefined;
  const record = l === 0 || p === 0 || c < s ? '#VALUE!' : undefined;
  const error = eitherError(negative, record);
  if (error !== undefined) return error;
  if (!whole(l) || !whole(p)) return open('partial-period');
  if (c === 0) return open('cost');
  if (p > l + 1) return open('period-range');
  const rate = roundHalfAway(1 - Math.pow(s / c, 1 / l), 3);
  const first = (c * rate * m) / 12;
  if (p === 1) return first;
  // The book value after the first period, then after each full period.
  const after = (k: number) => (c - first) * Math.pow(1 - rate, k - 1);
  if (p <= l) return after(p - 1) * rate;
  return (after(l) * rate * (12 - m)) / 12;
}

/**
 * The book value after `k` whole periods of a declining balance at `d` = factor/life, held at the
 * salvage once it reaches it (the second term of the minimum of 18.17.7.83).
 */
function bookValue(cost: number, salvage: number, d: number, k: number): number {
  if (k === 0) return cost;
  if (d >= 1) return salvage;
  return Math.max(cost * Math.exp(k * Math.log1p(-d)), salvage);
}

/** The DDB value of whole period `p`: the drop in book value. */
function ddbPeriod(cost: number, salvage: number, d: number, p: number): number {
  const before = bookValue(cost, salvage, d, p - 1);
  return before <= salvage ? 0 : Math.min(before * d, before - salvage);
}

/** DDB(cost, salvage, life, period, [factor]). */
export function ddb([cost, salvage, life, period, factor]: Args): Calc {
  const f = factor ?? 2;
  const c = cost!;
  const s = salvage!;
  const l = life!;
  const p = period!;
  if (f <= 0) return open('factor');
  if (l <= 0 || p <= 0) return open('domain');
  if (c <= 0) return open('cost');
  const error = eitherError(s < 0 ? '#NUM!' : undefined, c < s || p > l ? '#VALUE!' : undefined);
  if (error !== undefined) return error;
  if (!whole(p)) return open('partial-period');
  return ddbPeriod(c, s, f / l, p);
}

/**
 * Whether the straight-line switch can change a VDB value up to period `end` (`end` >= 1). By the
 * remaining book value: the switch starts where V*d*k < V - salvage, with V the book value before
 * the period and k the periods left; V*(1 - d*k) does not fall from one period to the next, so the
 * last period decides. By (cost - salvage)/life: DDB periods do not grow, so the last period decides.
 */
function switches(cost: number, salvage: number, life: number, d: number, end: number): boolean {
  const fixed = (cost - salvage) / life;
  if (ddbPeriod(cost, salvage, d, end) < fixed) return true;
  if (d >= 1) return false;
  const before = cost * Math.exp((end - 1) * Math.log1p(-d));
  return before * (1 - d * (life - end + 1)) > salvage;
}

/** VDB(cost, salvage, life, start-period, end-period, [factor], [no-switch-flag]). */
export function vdb(
  [cost, salvage, life, start, end, factor, noSwitch]: Args,
  count: number
): Calc {
  if (count >= 6 && factor === null) return open('factor');
  const f = factor ?? 2;
  const c = cost!;
  const s = salvage!;
  const l = life!;
  const a = start!;
  const b = end!;
  if (f <= 0) return open('factor');
  if (c <= 0 || c < s) return open('cost');
  if (l <= 0 || b <= 0) return open('domain');
  if (a > b || b > l) return open('period-order');
  if (s < 0 || a < 0) return '#NUM!';
  if (!whole(l) || !whole(a) || !whole(b)) return open('partial-period');
  const d = f / l;
  if (a < b && !(noSwitch ?? 0) && switches(c, s, l, d, b)) return open('switch');
  return bookValue(c, s, d, a) - bookValue(c, s, d, b);
}

/** SLN(cost, salvage, life). */
export function sln([cost, salvage, life]: Args): Calc {
  if (life === 0) return '#DIV/0!';
  return (cost! - salvage!) / life!;
}

/** SYD(cost, salvage, life, per). */
export function syd([cost, salvage, life, per]: Args): Calc {
  if (life === 0) return '#NUM!';
  return ((cost! - salvage!) * (life! - per! + 1) * 2) / (life! * (life! + 1));
}
