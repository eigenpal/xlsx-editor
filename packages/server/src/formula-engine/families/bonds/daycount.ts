/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Day counts and coupon dates of the bond family. The bases are those of the `basis` argument of
// ECMA-376 Part 1, 18.17.7.2 and 18.17.7.91: 0 US 30/360, 1 actual/actual, 2 actual/360,
// 3 actual/365 and 4 European 30/360.
import type { RunCounter } from '../../engine-limits';
import { addMonths, isLeapYear, isMonthEnd, type CivilDate, type DateSystem } from './calendar';

/** A day count basis of 18.17.7.2. */
export type Basis = 0 | 1 | 2 | 3 | 4;

/** Whether a date is 28 or 29 February, which each 30/360 text of the basis moves to 30. */
const isLateFebruary = (date: CivilDate) => date.m === 2 && (date.d === 28 || date.d === 29);

/**
 * The days from `a` to `b` by a 30/360 basis, as the subclauses state it. Each 28 or 29 February
 * moves to 30. With `allThirty` (basis 4, and basis 0 of 18.17.7.2) each day 31 moves to 30. Else
 * (basis 0 of the other subclauses) a first day 31 moves to 30, and a second day 31 moves to 30
 * unless the first date was 28 or 29 February. Then each month counts 30 days and each year 360.
 */
export function days360(a: CivilDate, b: CivilDate, allThirty: boolean): number {
  const febA = isLateFebruary(a);
  const d1 = febA || a.d === 31 ? 30 : a.d;
  let d2 = isLateFebruary(b) ? 30 : b.d;
  if (b.d === 31 && (allThirty || !febA)) d2 = 30;
  return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (d2 - d1);
}

/**
 * The days from serial day `a` to serial day `b` by a basis. `accrint` takes the basis 0 text of
 * 18.17.7.2, which moves each day 31 to 30.
 */
export function dayCount(
  a: number,
  b: number,
  basis: Basis,
  dates: DateSystem,
  accrint = false
): number {
  if (basis === 0 || basis === 4)
    return days360(dates.civil(a), dates.civil(b), basis === 4 || accrint);
  return b - a;
}

/** Whether the serial days from `a` to `b`, both included, hold a 29 February. */
function holdsLeapDay(a: number, b: number, dates: DateSystem, counter: RunCounter): boolean {
  const from = dates.civil(a).y;
  const to = dates.civil(b).y;
  // One step for each calendar year that the check reads.
  counter.step(to - from + 1);
  for (let y = from; y <= to; y += 1)
    if (isLeapYear(y)) {
      const leap = dates.serial({ y, m: 2, d: 29 });
      if (leap >= a && leap <= b) return true;
    }
  return false;
}

/**
 * The days of the year of a basis for the span from `a` to `b` (serial days). For actual/actual the
 * year has 366 days when the span holds a 29 February, else 365 (basis 1 of 18.17.7.2).
 */
export function yearDays(
  a: number,
  b: number,
  basis: Basis,
  dates: DateSystem,
  counter: RunCounter
): number {
  if (basis === 0 || basis === 2 || basis === 4) return 360;
  if (basis === 3) return 365;
  return holdsLeapDay(a, b, dates, counter) ? 366 : 365;
}

/** The coupon dates around a settlement date: the previous one, the next one, and their count. */
export interface Coupons {
  /** The last coupon date on or before settlement, and the first one after it (serial days). */
  readonly previous: number;
  readonly next: number;
  /** The count of coupon dates after settlement, up to maturity included. */
  readonly count: number;
}

/**
 * The quasi-coupon dates anchored on `anchor`: date k is `k x 12 / frequency` months after it, on
 * the day of the anchor or on the last day of a shorter month; when the anchor is the last day of
 * its month, so is each date.
 */
export function quasiDates(anchor: number, frequency: number, dates: DateSystem) {
  const step = 12 / frequency;
  const end = dates.civil(anchor);
  const eom = isMonthEnd(end);
  const at = (k: number) => dates.serial(addMonths(end, k * step, eom));
  /** The greatest k whose date is on or before `day`. It reads at most two dates past its estimate. */
  const indexAt = (day: number) => {
    const c = dates.civil(day);
    let k = Math.floor(((c.y - end.y) * 12 + (c.m - end.m)) / step);
    while (at(k) > day) k -= 1;
    while (at(k + 1) <= day) k += 1;
    return k;
  };
  return { at, indexAt };
}

/**
 * The coupon dates of a security that pays `frequency` coupons a year and matures on `maturity`:
 * the quasi-coupon dates anchored on maturity, up to maturity.
 */
export function coupons(
  settlement: number,
  maturity: number,
  frequency: number,
  dates: DateSystem
): Coupons {
  const q = quasiDates(maturity, frequency, dates);
  const k = q.indexAt(settlement);
  return { previous: q.at(k), next: q.at(k + 1), count: -k };
}

/**
 * The normal length NL of a quasi-coupon period from `start` to `end` (18.17.7.2, 18.17.7.244): the
 * days of the year of the basis divided by the frequency. For actual/actual the measured cases hold
 * 365 / frequency for periods without a 29 February. No rule of the text matches the measured
 * periods that hold one, so such a period gives null: the call is not calculated.
 */
export function normalLength(
  start: number,
  end: number,
  basis: Basis,
  frequency: number,
  dates: DateSystem,
  counter: RunCounter
): number | null {
  if (basis !== 1) return (basis === 3 ? 365 : 360) / frequency;
  return holdsLeapDay(start, end, dates, counter) ? null : 365 / frequency;
}

/** The days of the coupon period that holds settlement, by a basis (E of 18.17.7.257). */
export function periodDays(c: Coupons, basis: Basis, frequency: number): number {
  if (basis === 1) return c.next - c.previous;
  return (basis === 3 ? 365 : 360) / frequency;
}
