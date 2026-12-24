/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RATE (ECMA-376 Part 1, 18.17.7.270): the rate that solves the annuity relation of 18.17.7.263.
//
// In order of time the relation has an amount at 0, equal payments at 1 to n - 1, and an amount
// at n. The first payment (type 1) is due with pv, and the last one (type 0) with fv. For n of at
// least 1 the relation is, with x = log(1 + rate),
//   start + pmt * S(x) + end * e^(-nx) = 0, S(x) = (1 - e^(-(n-1)x)) / (e^x - 1).
// This also holds for an n that is not whole.
//
// - The three amounts have one change of sign: one rate above -1 solves them. A loan, a loan with
//   a final balance, a savings plan with or without a first deposit, and an investment are such
//   cases. The rate comes from `increasingRoot`, and a guess above -1 cannot change it. The
//   record gives the same rate for guess 0.1, 1 and 2.
// - They have no change of sign: no rate solves them. The record gives #N/A where the
//   subclause gives #NUM! for an iteration that does not converge: open.
// - They have two changes of sign: two rates can solve them ("zero or more solutions"), and the
//   guess selects the one that Newton's iteration reaches. RATE(2,-230,100,362) is 0.1, and it
//   is 0.2 from guess 0.5. An iteration that does not settle is open. IRR refuses such values,
//   because 18.17.7.173 speaks of one rate.
// - A guess at or below -1 has no discount factor: open.
// - nper 0, where the subclause is silent, is #VALUE! (the record). A negative nper has no
//   evidence: open. For nper between 0 and 1 the order of the amounts is not defined, so the
//   call has only the iteration.
import type { FunctionContext } from '../../functions/table';
import { geometric } from '../bonds/solve';
import { compoundReturn } from './balance';
import { annuityValue, newton, open, type Calc } from './calc';
import { increasingRoot, logRatio } from './root';

/** The guess of 18.17.7.270 when it is omitted. */
const DEFAULT_GUESS = 0.1;

/** The rate of `n` payments `pmt`, with the timing `t` read already. */
export function annuityRate(
  n: number,
  pmt: number,
  pv: number,
  fv: number,
  t: 0 | 1,
  guess: number | null | undefined,
  context: FunctionContext
): Calc {
  if (n === 0) return '#VALUE!';
  if (n < 0) return open('domain');
  const first = guess ?? DEFAULT_GUESS;
  if (first <= -1) return open('no-convergence');
  if (n >= 1) {
    const rate = singleRate(n, pmt, pv, fv, t, context);
    if (rate !== 'several') return rate;
  }
  const rate = newton(
    first,
    (x) => annuityValue(x, n, pmt, pv, fv, t),
    () => {
      context.counter.step(1);
      return true;
    }
  );
  return rate ?? open('no-convergence');
}

/** The rate of amounts with at most one change of sign, or `several` for any other amounts. */
function singleRate(
  n: number,
  pmt: number,
  pv: number,
  fv: number,
  t: 0 | 1,
  context: FunctionContext
): Calc | 'several' {
  context.counter.step(1);
  // A power of two keeps every sum below finite, and the amounts far from the subnormal range.
  const largest = Math.max(Math.abs(pmt), Math.abs(pv), Math.abs(fv));
  const scale = largest > 2 ** 900 ? 2 ** -64 : largest < 2 ** -900 ? 2 ** 120 : 1;
  const paid = pmt * scale;
  const start = pv * scale + (t === 1 ? paid : 0);
  const end = fv * scale + (t === 0 ? paid : 0);
  const middle = n > 1 ? paid : 0;
  const signs = [start, middle, end].filter((v) => v !== 0).map(Math.sign);
  // Every rate solves three amounts of zero. The guess is one of them.
  if (signs.length === 0) return 'several';
  const changes = signs.filter((s, i) => i > 0 && s !== signs[i - 1]).length;
  if (changes === 0) return open('no-convergence');
  if (changes > 1) return 'several';
  const a = Math.abs(start);
  const p = Math.abs(middle);
  const b = Math.abs(end);
  let rate: number | undefined;
  // With no payment at all the amounts keep every digit that they have.
  if (pmt === 0) rate = compoundReturn(n, Math.abs(pv), Math.abs(fv));
  else if (p === 0) rate = compoundReturn(n, a, b);
  else {
    // One end amount has a sign of its own. If it is the later one, count the time backwards from
    // it. That changes the sign of x only, because the payments are equal.
    const forward = start !== 0 && Math.sign(start) !== Math.sign(middle);
    const x = forward ? levelRoot(n, a, p, b, context) : levelRoot(n, b, p, a, context);
    if (x !== undefined) rate = Math.expm1(forward ? x : -x);
  }
  return rate !== undefined && rate > -1 && Number.isFinite(rate) ? rate : open('no-convergence');
}

/**
 * The x at which `single` at time 0 is worth `p` at each time from 1 to n - 1 and `other` at n. The
 * later amounts lose value as x rises, so the logarithm of the quotient rises strictly, and its
 * slope is their mean discounted time. No term cancels. Each evaluation is a fixed amount of
 * work, whatever the count of payments, and counts one step.
 */
function levelRoot(
  n: number,
  single: number,
  p: number,
  other: number,
  context: FunctionContext
): number | undefined {
  return increasingRoot((x) => {
    context.counter.step(1);
    const u = Math.abs(x);
    const level = geometric(n - 1, u);
    if (x >= 0) {
      // Factors relative to the first payment.
      const last = other * Math.exp(-(n - 1) * u);
      const body = p * level.sum + last;
      const mean = (p * level.sum * level.mean + last * (n - 1)) / body;
      return { value: x + logRatio(single, body), slope: 1 + mean };
    }
    if (other === 0) {
      // Factors relative to the last payment.
      return { value: (n - 1) * x + logRatio(single, p * level.sum), slope: n - 1 - level.mean };
    }
    // Factors relative to the time n.
    const payments = p * Math.exp(-u) * level.sum;
    const body = payments + other;
    const before = (payments * (1 + level.mean)) / body;
    return { value: n * x + logRatio(single, body), slope: n - before };
  }, n);
}
