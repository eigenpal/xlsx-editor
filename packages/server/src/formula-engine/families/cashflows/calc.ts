/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The shared part of the cash flow family: the outcome of a call, the conversion of its
// one-value arguments, and the stable forms of compound growth that the annuity and the
// depreciation functions use.
//
// "The record" in this family means the committed cases in `__tests__/cashflows-record.test.ts`.
//
// Evidence order: a clear subclause first. Where the subclause is silent, the record decides. Where
// the subclause and the record give different results for one condition, or no evidence exists,
// the mode is open: the call refuses and names its gap. The bond family has the same order, but
// there a result that the subclause states is given also where a recorded case differs
// (`../bonds/args.ts`). Neither family replaces a stated result with a recorded one.
import {
  errorValue,
  numberResult,
  type FormulaError,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../../formula/formula-values';
import type { StackValue } from '../../evaluate';
import { numberArg, type FunctionArg, type FunctionContext } from '../../functions/table';

/** The reason that a call is open. */
export type CashflowGap =
  /** A payment timing other than 0 or 1: the subclause gives #NUM!, the record a value. */
  | 'type'
  /** A rate, a count of periods or a value outside the subclause domain, where the record differs. */
  | 'domain'
  /** A start period or an end period out of order, where the subclause and the record differ. */
  | 'period-order'
  /** A period that is not a whole number, where no evidence gives its reading. */
  | 'partial-period'
  /** A month of the first year outside 1 to 12, empty, or not a whole number. */
  | 'month'
  /** An empty or non-positive factor, where the subclause and the record differ. */
  | 'factor'
  /** A cost below the salvage or of zero, where the evidence is unclear or conflicts. */
  | 'cost'
  /** A period after the last period that the subclause describes. */
  | 'period-range'
  /** A depreciation where the switch to straight-line changes the result. */
  | 'switch'
  /**
   * A fraction below 1 or a negative price, where the subclause and the record differ, or a
   * fraction of 10, 100 and so on, where 18.17.7.95 has two readings.
   */
  | 'fraction'
  /** Values without a change of sign, where the subclause and the record give different errors. */
  | 'sign-change'
  /** Values with more than one change of sign, so that more than one rate can solve them. */
  | 'multiple-roots'
  /** An iteration that leaves the domain or does not settle. */
  | 'no-convergence'
  /** A list that needs more steps than the calls over lists have left in the run (`root.ts`). */
  | 'list-steps'
  /** A value of a list with no evidence or with conflicting evidence: an error, a logical value or a text. */
  | 'list-value'
  /** Values and dates of different counts, where the subclause and the record give different errors. */
  | 'count-mismatch'
  /** A date before the first date, where the record of XIRR gives a value. */
  | 'date-order'
  /** A date whose range depends on the date system, which the engine does not know. */
  | 'date-range'
  /** A guess of several values. */
  | 'guess-shape'
  /** Two conditions with different errors and no evidence of their order. */
  | 'error-order';

/** An open call: it refuses with its gap. */
export interface Open {
  readonly kind: 'open';
  readonly gap: CashflowGap;
}

export const open = (gap: CashflowGap): Open => ({ kind: 'open', gap });

/** The outcome of a call: a value, or an open mode. */
export type Outcome = StackValue | Open;

/** A computed number, an error code, or an open mode. */
export type Calc = number | FormulaError | Open;

/** The outcome of a computed number: a number that is not finite is #NUM! (18.17.5.4). */
export function outcomeOf(calc: Calc): Outcome {
  if (typeof calc === 'number') return numberResult(calc);
  if (typeof calc === 'string') return errorValue(calc);
  return calc;
}

/**
 * The error of two conditions: a subclause error and a record error. Both, with different codes,
 * have no evidence of their order, so the call is open.
 */
export function eitherError(
  standard: FormulaError | undefined,
  record: FormulaError | undefined
): FormulaError | Open | undefined {
  if (standard !== undefined && record !== undefined && standard !== record)
    return open('error-order');
  return standard ?? record;
}

/**
 * The numbers of one-value arguments, in order, with `null` for an empty argument:
 * the first unsupported argument, else the first error, else the first conversion that stops,
 * as ROUND of the math group reads its arguments. A text counts its code units.
 */
export function numbers(
  args: readonly FunctionArg[],
  context: FunctionContext
): (number | null)[] | Stop {
  const values = args as readonly (OperandValue | Unsupported | null)[];
  for (const v of values) if (v !== null && v.kind === 'unsupported') return v;
  for (const v of values) if (v !== null && v.kind === 'error') return v;
  const out: (number | null)[] = [];
  for (const v of values) {
    if (v === null) {
      out.push(null);
      continue;
    }
    const n = numberArg(v, context.counter);
    if (typeof n !== 'number') return n;
    out.push(n);
  }
  return out;
}

/** Whether `x` is a whole number. */
export const whole = (x: number): boolean => Number.isInteger(x);

/**
 * Compound growth over `n` periods at `rate`: `g` = (1+rate)^n and the annuity factor
 * `a` = ((1+rate)^n - 1) / rate, which is `n` at rate 0. Above rate -1 both come from
 * `log1p` and `expm1`, so a small rate keeps its digits. At or below rate -1 the plain power
 * holds the formula of 18.17.7.263; a power that has no real value is NaN, so the result is #NUM!.
 */
export function growth(rate: number, n: number): { g: number; a: number } {
  if (rate === 0) return { g: 1, a: n };
  if (rate > -1) {
    const l = n * Math.log1p(rate);
    return { g: Math.exp(l), a: Math.expm1(l) / rate };
  }
  const g = Math.pow(1 + rate, n);
  return { g, a: (g - 1) / rate };
}

/**
 * The value of 18.17.7.263 at a rate: pv*(1+rate)^nper + pmt*(1+rate*type)*a + fv, and its
 * derivative by the rate. RATE solves it for zero. The derivative of the annuity factor near
 * rate 0 is its limit n(n-1)/2: an approximate slope changes only the path of the iteration,
 * never the value that it settles on.
 */
export function annuityValue(
  rate: number,
  nper: number,
  pmt: number,
  pv: number,
  fv: number,
  type: number
): { f: number; slope: number } {
  // At large positive growth, solve the same equation in present units.
  // The discount can reach zero while the interest rate remains finite.
  const log = nper * Math.log1p(rate);
  if (log > 1) {
    const d = Math.exp(-log);
    const dd = (-nper * d) / (1 + rate);
    const factor = -Math.expm1(-log);
    const timed = pmt * (1 + rate * type);
    // Multiplication by the positive rate makes the equation linear
    // in the limit. Do this only away from the root at zero.
    return {
      f: pv * rate + timed * factor + fv * rate * d,
      slope: pv + pmt * type * factor - timed * dd + fv * (d + rate * dd),
    };
  }
  const { g, a } = growth(rate, nper);
  const f = pv * g + pmt * (1 + rate * type) * a + fv;
  const dg = (nper * g) / (1 + rate);
  const da = Math.abs(rate) > 1e-7 ? (dg - a) / rate : (nper * (nper - 1)) / 2;
  return { f, slope: pv * dg + pmt * type * a + pmt * (1 + rate * type) * da };
}

/** The largest count of iterations of RATE and IRR. A fixed bound, never from a file. */
export const MAX_NEWTON_STEPS = 64;

/** The relative change of a rate at which an iteration has settled. */
export const SETTLED = 1e-13;

/**
 * Newton's iteration from `guess` (the method that 18.17.7.270 and 18.17.7.173 leave to the
 * implementation). Every iterate stays above rate -1, where the discount factor is positive. An
 * iterate at or below -1, a flat or non-finite slope, or no settled step within
 * `MAX_NEWTON_STEPS` gives `undefined`. `charge` counts the work of each step before it. When
 * it gives false, the iteration ends as if it had not settled.
 */
export function newton(
  guess: number,
  value: (rate: number) => { f: number; slope: number },
  charge: () => boolean
): number | undefined {
  let rate = guess;
  if (!(rate > -1) || !Number.isFinite(rate)) return undefined;
  for (let i = 0; i < MAX_NEWTON_STEPS; i += 1) {
    if (!charge()) return undefined;
    const { f, slope } = value(rate);
    if (!Number.isFinite(f) || !Number.isFinite(slope)) return undefined;
    if (f === 0) return rate;
    if (slope === 0) return undefined;
    const next = rate - f / slope;
    if (!(next > -1) || !Number.isFinite(next)) return undefined;
    if (Math.abs(next - rate) <= SETTLED * Math.max(1, Math.abs(next))) return next;
    rate = next;
  }
  return undefined;
}
