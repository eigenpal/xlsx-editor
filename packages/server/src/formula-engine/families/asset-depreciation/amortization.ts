/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// AMORLINC (ECMA-376 Part 1, 18.17.7.8) and AMORDEGRC (18.17.7.7): the depreciation of one
// accounting period of an asset. Both take cost, date-purchased, first-period, salvage, period,
// rate and an optional basis, each a number.
//
// What the subclauses settle, and how this file reads them:
// - #NUM! for a cost, a salvage, a period or a rate below 0, for a date outside the date system
//   (18.17.4.1), and for a truncated basis outside 0 to 4. AMORDEGRC also gives #NUM! for a life
//   (1/rate) between 0 and 1, 1 and 2, 2 and 3, or 4 and 5.
// - Period 0 is the first period, from date-purchased to first-period: the purchase "in the middle
//   of the accounting period" is prorated by the year fraction of the basis. The basis table of
//   each subclause gives the day count (30/360, actual) and the days of the year (360, 365, or 366
//   when the span holds a 29 February). Each later period is one whole year. The example of
//   18.17.7.8 holds this: period 1 is cost x rate = 2400 x 0.15 = 360.
// - AMORDEGRC multiplies the rate by the coefficient of the life (1.5 between 3 and 4 years, 2
//   between 5 and 6, 2.5 above 6), and each period depreciates the book value that is left. Its
//   example holds whole amounts: 776.00 for period 1 needs a whole period 0 (round(329.9...) or
//   round(330.4) = 330), then round(2070 x 0.375) = round(776.25) = 776. Without rounding the
//   value is 776.43 or 776.10. So each AMORDEGRC amount rounds to a whole unit, and the book value
//   falls by the rounded amount. 18.17.7.8 states no rounding, so AMORLINC does not round.
// - Each function returns depreciation "until the last period of the life of the assets or until
//   the cumulated value of depreciation is greater than the cost of the assets minus the salvage
//   value" (18.17.7.7; 18.17.7.8 is "similar"). A period after the cumulated value passed that
//   limit gives 0, and a period after the last possible period of the life gives 0.
//
// Open modes, where the text is silent or reads two ways (the call refuses and names its gap):
// - `partial-period`: a period that is not whole.
// - `first-period`: a first-period before date-purchased, or a first period longer than a year.
// - `salvage`: the period where the cumulated value passes cost - salvage. It can give the full
//   amount ("until ... greater than") or the rest that keeps the limit.
// - `life-boundary`: AMORDEGRC with a life of exactly 3, 4 or 5 years: the table gives a
//   coefficient for one neighbor range and #NUM! for the other.
// - `final-periods`: AMORDEGRC periods where its rate "grows to 50 percent for the period preceding
//   the last period, and grows to 100 percent for the last period". The text does not fix which
//   period is the last when the life is not whole or the first period is short, so every period
//   from floor(life) - 2 to ceil(life) is open: that holds each reading.
// - `half-unit`: an AMORDEGRC amount exactly halfway between two whole units: no evidence gives the
//   direction.
// - `period-limit`: an AMORDEGRC period past `MAX_DEGRESSIVE_PERIODS` whose amount is not yet 0.
//
// Cost: AMORLINC has a closed form, so no argument bounds a loop. AMORDEGRC steps one period at a
// time, at most `MAX_DEGRESSIVE_PERIODS` steps, and each step is charged to the run counter before
// its work. A rounded amount of 0 leaves the book value as it is, so the steps stop there.
import type { StackValue } from '../../evaluate';
import { basisOf, dayOf, NUM, type Env, type Numbers } from '../bonds/args';
import { dayCount, yearDays } from '../bonds/daycount';

/** At most this many AMORDEGRC periods are stepped for one call. */
export const MAX_DEGRESSIVE_PERIODS = 1000;

/** Why a call is open. */
export type AmortizationGap =
  | 'partial-period'
  | 'first-period'
  | 'salvage'
  | 'life-boundary'
  | 'final-periods'
  | 'half-unit'
  | 'period-limit';

/** An open call: it refuses with its gap. */
export interface Open {
  readonly kind: 'open';
  readonly gap: AmortizationGap;
}

const open = (gap: AmortizationGap): Open => ({ kind: 'open', gap });

/** The outcome of a call: a number, an error of the subclause, or an open mode. */
export type Amortization = number | StackValue | Open;

/** The checked arguments of a call. */
interface Asset {
  readonly cost: number;
  /** The year fraction of the first period, from 0 to 1. */
  readonly fraction: number;
  /** cost - salvage: the cumulated value that the depreciation reaches. */
  readonly limit: number;
  readonly period: number;
  readonly rate: number;
}

/** The arguments of a call, #NUM! for a condition of the subclause, or an open mode. */
function assetOf(n: Numbers, env: Env): Asset | StackValue | Open {
  const [cost, purchased, first, salvage, period, rate] = n as readonly number[];
  const start = dayOf(purchased, env.dates);
  const end = dayOf(first, env.dates);
  const basis = basisOf(n[6]);
  if (cost! < 0 || salvage! < 0 || period! < 0 || rate! < 0) return NUM;
  if (start === null || end === null || basis === null) return NUM;
  if (!Number.isInteger(period)) return open('partial-period');
  if (start > end) return open('first-period');
  const days = dayCount(start, end, basis, env.dates);
  const fraction = days / yearDays(start, end, basis, env.dates, env.counter);
  if (!(fraction >= 0 && fraction <= 1)) return open('first-period');
  return { cost: cost!, fraction, limit: cost! - salvage!, period: period!, rate: rate! };
}

const isAsset = (a: Asset | StackValue | Open): a is Asset => 'fraction' in a;

/**
 * The amount of period `period`, given the amount of the period (`amount`) and the cumulated value
 * of the periods before it (`before`), against the limit cost - salvage: the amount while the sum
 * keeps the limit, 0 once the limit was passed before, else the open crossing.
 */
function limited(amount: number, before: number, limit: number): number | Open {
  if (before > limit) return 0;
  return before + amount <= limit ? amount : open('salvage');
}

/** AMORLINC (18.17.7.8). */
export function amorlinc(n: Numbers, env: Env): Amortization {
  const asset = assetOf(n, env);
  if (!isAsset(asset)) return asset;
  const { cost, fraction, limit, period, rate } = asset;
  const yearly = cost * rate;
  if (!Number.isFinite(yearly)) return NUM;
  const first = yearly * fraction;
  if (period === 0) return limited(first, 0, limit);
  // The periods before `period`: the first one, then period - 1 whole years.
  const before = first + (period - 1) * yearly;
  return limited(yearly, before, limit);
}

/**
 * The depreciation coefficient of a life (18.17.7.7), #NUM! for the ranges that the subclause
 * refuses, or the open boundary. A life of exactly 6 years is "between 5 and 6" (it is not "more
 * than 6"); a life of 1 or 2 is between two refused ranges.
 */
function coefficient(life: number): number | StackValue | Open {
  if (life > 6) return 2.5;
  if (life > 5) return 2;
  if (life === 3 || life === 4 || life === 5) return open('life-boundary');
  if (life > 3 && life < 4) return 1.5;
  return NUM;
}

/** A whole amount, or the open half unit. */
function whole(x: number): number | Open {
  const floor = Math.floor(x);
  if (x - floor === 0.5) return open('half-unit');
  return x - floor > 0.5 ? floor + 1 : floor;
}

/** AMORDEGRC (18.17.7.7). */
export function amordegrc(n: Numbers, env: Env): Amortization {
  const asset = assetOf(n, env);
  if (!isAsset(asset)) return asset;
  const { cost, fraction, limit, period, rate } = asset;
  // A rate of 0 is a life above 6 years.
  const life = rate === 0 ? Number.POSITIVE_INFINITY : 1 / rate;
  const c = coefficient(life);
  if (typeof c !== 'number') return c;
  const degressive = rate * c;
  if (!Number.isFinite(cost * degressive)) return NUM;
  // Every reading of the last period lies at or before ceil(life), and the preceding period at or
  // after floor(life) - 2.
  if (period > Math.ceil(life)) return 0;
  const finalFrom = Math.floor(life) - 2;
  let book = cost;
  let before = 0;
  for (let k = 0; k <= period; k += 1) {
    if (before > limit) return 0;
    if (k >= finalFrom) return open('final-periods');
    if (k >= MAX_DEGRESSIVE_PERIODS) return open('period-limit');
    env.counter.step();
    const amount = whole(book * degressive * (k === 0 ? fraction : 1));
    if (typeof amount !== 'number') return amount;
    const shown = limited(amount, before, limit);
    if (k === period || typeof shown !== 'number') return k === period ? shown : 0;
    // A period of 0 leaves the book value, so each later period before the final ones is 0 too.
    if (amount === 0 && k > 0) return period >= finalFrom ? open('final-periods') : 0;
    before += amount;
    book -= amount;
  }
  return 0;
}
