/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rate that balances dated amounts: IRR (ECMA-376 Part 1, 18.17.7.173), XIRR (18.17.7.349),
// YIELD (18.17.7.353) and ODDFYIELD (18.17.7.242). Every one solves for x = log(1 + rate), so
// each finite x is a rate above -1 and a negative rate needs no separate case.
//
// Let P be the present value of the amounts before the change of sign and Q the value of those
// after it, both as magnitudes. With the time origin between the two groups, P grows with x and Q
// falls. So log P - log Q rises strictly. Its slope is the mean discounted time of Q less
// that of P. There is at most one root, and no term of a sum or of the slope cancels.
import { coefficient, rounded } from '../reductions/binary';
import type { RunCounter } from '../../engine-limits';

/** A strictly increasing function at a point, and its slope there. */
export interface Point {
  readonly value: number;
  readonly slope: number;
}

/** The largest count of evaluations of one call. A fixed bound, never from a file. */
export const MAX_PASSES = 32;
/** exp() of a value outside this range is zero or not finite. */
const MAX_LOG = 745;

/**
 * The root of an increasing function by Newton steps from zero, or `undefined` when none settles.
 * `span` bounds the time between any two amounts, in the unit of 1/x. A last step below
 * 1E-8 / span changes each discount factor by less than 1E-8. The part that the tangent
 * leaves out is the square of that, below the precision of a double. The sign of each value
 * bounds the root, so a step that leaves the bounds is replaced by their middle.
 */
export function increasingRoot(
  evaluate: (x: number) => Point | undefined,
  span: number
): number | undefined {
  let low = -MAX_LOG;
  let high = MAX_LOG;
  let x = 0;
  for (let i = 0; i < MAX_PASSES; i += 1) {
    const point = evaluate(x);
    if (!point || !Number.isFinite(point.value) || !(point.slope > 0)) return undefined;
    if (point.value === 0) return x;
    if (point.value > 0) high = x;
    else low = x;
    const step = point.value / point.slope;
    if (Math.abs(step) * span <= 1e-8) return x - step;
    // Over a very long span, one unit in the last place of x is above that bound. A step of such
    // a size has settled too. The part that the tangent leaves out is at most half of it.
    if (Math.abs(step) <= 4 * Number.EPSILON * Math.abs(x) && Math.abs(step) * span <= 1)
      return x - step;
    const next = x - step;
    x = next > low && next < high ? next : low + (high - low) / 2;
    if (x === low || x === high) return undefined;
  }
  return undefined;
}

/** The logarithm of a quotient of positive numbers, exact at one and accurate near it. */
export function logRatio(a: number, b: number): number {
  const change = (a - b) / b;
  return Math.abs(change) < 0.5 ? Math.log1p(change) : Math.log(a) - Math.log(b);
}

/**
 * The most steps that IRR and XIRR add to one run, besides the cells that they read. The steps
 * also count on the run. The calls share this part, so lists that use it up refuse their own
 * calls and leave the rest of the run to the other formulas.
 */
export const MAX_LIST_STEPS = 90_000;
const used = new WeakMap<RunCounter, number>();

/** Count one pass over `n` amounts, or give false when the shared part has no room for it. */
export function listPass(counter: RunCounter, n: number): boolean {
  const total = (used.get(counter) ?? 0) + n;
  if (total > MAX_LIST_STEPS) return false;
  counter.step(n);
  used.set(counter, total);
  return true;
}

/** The columns of a solved list: the amounts, and for XIRR their days. */
export type Columns = readonly (readonly number[])[];

interface Solved {
  readonly columns: Columns;
  readonly rate: number;
}
const solved = new WeakMap<RunCounter, Solved[]>();
/** The most lists that one run remembers. */
const MAX_SOLVED = 4;

/**
 * The rate of a list that this run solved already, or `undefined`. A sheet often names one list
 * in several calls, such as IF(IRR(A1:A9)>0,IRR(A1:A9),0). Each call still reads its cells. A
 * comparison of every value then replaces the search, and counts one pass. Only a list with the
 * same length, first and last values is compared, and at most one for each call.
 */
export function recallRate(counter: RunCounter, columns: Columns): number | undefined {
  const n = columns[0]!.length;
  const known = solved
    .get(counter)
    ?.find(
      (s) =>
        s.columns.length === columns.length &&
        s.columns.every((c, k) => c.length === n && c[0] === columns[k]![0]) &&
        s.columns.every((c, k) => c[n - 1] === columns[k]![n - 1])
    );
  if (!known || !listPass(counter, n)) return undefined;
  const same = known.columns.every((c, k) => c.every((v, i) => v === columns[k]![i]));
  return same ? known.rate : undefined;
}

/** Remember the rate of a list for the rest of the run. The oldest one makes room. */
export function rememberRate(counter: RunCounter, columns: Columns, rate: number): void {
  const list = solved.get(counter) ?? [];
  if (list.length >= MAX_SOLVED) list.shift();
  list.push({ columns, rate });
  solved.set(counter, list);
}

/**
 * Amounts at distinct times, one for each time, in any order. A merged amount is an integer in
 * units of 2^-1074 (`coefficient`).
 */
export type Amounts = readonly (readonly [time: number, amount: number | bigint])[];

/** A group of amounts of one sign, and the first and the last time of the group. */
interface Side {
  first: number;
  last: number;
}

/** The changes of sign of the amounts in order of time. More than one counts as two. */
export function signOrder(amounts: Amounts): 0 | 1 | 2 {
  const [positive, negative] = sides(amounts);
  if (positive.first > positive.last || negative.first > negative.last) return 0;
  return positive.last < negative.first || negative.last < positive.first ? 1 : 2;
}

function sides(amounts: Amounts): readonly [Side, Side] {
  const positive: Side = { first: Infinity, last: -Infinity };
  const negative: Side = { first: Infinity, last: -Infinity };
  for (const [time, amount] of amounts) {
    if (!amount) continue;
    const side = amount > 0 ? positive : negative;
    side.first = Math.min(side.first, time);
    side.last = Math.max(side.last, time);
  }
  return [positive, negative];
}

/** A sum of positive terms that carries the rounding error of each addition. */
class Total {
  private sum = 0;
  private lost = 0;
  /** The sum of each term times its distance from the anchor. */
  moment = 0;
  add(term: number, distance: number) {
    const next = this.sum + term;
    this.lost += this.sum >= term ? this.sum - next + term : term - next + this.sum;
    this.sum = next;
    this.moment += term * distance;
  }
  get value() {
    return this.sum + this.lost;
  }
}

/**
 * The rate for which amounts with one change of sign have a present value of zero (18.17.7.349),
 * `'work'` when the shared steps end first, or `undefined` when no finite rate settles. Each
 * evaluation reads every amount once and counts one step for it.
 */
export function balancingRate(amounts: Amounts, counter: RunCounter): number | 'work' | undefined {
  const [positive, negative] = sides(amounts);
  const inflowFirst = positive.last < negative.first;
  const early = inflowFirst ? positive : negative;
  const late = inflowFirst ? negative : positive;
  // A sum of amounts near the largest double must stay finite.
  let largest = 0;
  for (const [, amount] of amounts) largest = Math.max(largest, Math.abs(size(amount, false)));
  const small = largest > 2 ** 900;
  const flows = amounts.flatMap(([time, amount]) => {
    const value = size(amount, small);
    return value === 0 ? [] : [[time, Math.abs(value), value > 0 === inflowFirst] as const];
  });
  let spent = false;
  const x = increasingRoot((at) => {
    if (!listPass(counter, amounts.length)) {
      spent = true;
      return undefined;
    }
    // Discount each group from the end where its factors are at most one.
    const a = at >= 0 ? early.first : early.last;
    const b = at >= 0 ? late.first : late.last;
    const before = new Total();
    const after = new Total();
    for (const [time, value, isEarly] of flows) {
      const distance = time - (isEarly ? a : b);
      (isEarly ? before : after).add(value * Math.exp(-distance * at), distance);
    }
    return {
      value: (b - a) * at + logRatio(before.value, after.value),
      slope: b + after.moment / after.value - (a + before.moment / before.value),
    };
  }, late.last - early.first);
  if (spent) return 'work';
  if (x === undefined) return undefined;
  const rate = Math.expm1(x);
  return rate > -1 && Number.isFinite(rate) ? rate : undefined;
}

function size(amount: number | bigint, small: boolean): number {
  if (typeof amount === 'number') return small ? amount * 2 ** -64 : amount;
  return rounded(amount, small ? 1n << 64n : 1n);
}

/** Add an amount to a time exactly. A single amount stays a number. */
export function mergeAmount(at: Map<number, number | bigint>, time: number, amount: number) {
  const known = at.get(time);
  if (known === undefined) at.set(time, amount);
  else at.set(time, (typeof known === 'bigint' ? known : coefficient(known)) + coefficient(amount));
}
