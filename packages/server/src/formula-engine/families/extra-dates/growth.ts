/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PDURATION and RRI of the extra dates family, with the signatures of `profile.ts`: the nper and
// the rate of the annuity relation of ECMA-376 Part 1, 18.17.7.263, with no payment and the
// present value as an outflow:
//   -pv*(1+rate)^nper + fv = 0, so (1+rate)^nper = fv/pv.
//
// - Arguments convert as the cash flow family converts them (`numbers`): the first unsupported
//   argument, then the first error, then the first conversion that stops. No argument is empty.
// - The relation has one real solution only for pv > 0 and fv > 0, with rate > -1 and rate not 0
//   for PDURATION, and periods > 0 for RRI. Any other value is open (`domain`): no text gives the
//   error of these spellings, and an error would be a guess.
// - PDURATION is NPER of the cash flow family with pmt 0 and type 0 (`nper`), which gives
//   ln(fv/pv)/ln(1+rate) through `log1p`; where the quotient leaves the range of a double, the
//   logarithms are taken apart, ln(fv) - ln(pv). RRI is expm1(ln(fv/pv)/periods), the closed form
//   of the root that RATE (18.17.7.270) finds by iteration: no iteration is needed, so none can
//   fail to converge. Its ln(fv/pv) is log1p((fv - pv)/pv), which keeps the digits of a ratio near
//   1 (RRI(1,100,125) is exactly 0.25), or ln(fv) - ln(pv) where that quotient is not finite.
// - Each result is checked against the relation through `growth`, the compound growth of the
//   cash flow family: |pv*(1+rate)^nper - fv| <= TOLERANCE * fv. A result that is not finite is
//   open (`range`); a result outside the tolerance is open (`residual`).
// - Each call does a fixed amount of work: no loop depends on an argument.
import { numberResult } from '../../../formula/formula-values';
import type { FunctionArg, FunctionContext } from '../../functions';
import { compoundReturn } from '../cashflows/balance';
import { nper } from '../cashflows/annuity';
import { growth, numbers } from '../cashflows/calc';
import { open, type Outcome } from './dates';

/**
 * The relative residual that a result must hold. The growth (1+rate)^nper comes from
 * exp(nper*log1p(rate)), whose relative error is about |ln(fv/pv)| times the double precision
 * 2^-52: at most about 1.6e-13 for the largest ratio of two positive doubles (ln ≈ 1418).
 */
export const TOLERANCE = 1e-12;

/** Whether `rate` and `n` hold pv*(1+rate)^n = fv within `TOLERANCE`. */
function holds(rate: number, n: number, pv: number, fv: number): boolean {
  const { g } = growth(rate, n);
  // Compare in logarithms, so a growth past the range of a double is still checked: its
  // logarithm is n*ln(1+rate), which `growth` takes the exponential of.
  const lnG = Number.isFinite(g) && g > 0 ? Math.log(g) : n * Math.log1p(rate);
  const lhs = Math.log(pv) + lnG;
  if (!Number.isFinite(lhs)) return false;
  return Math.abs(Math.expm1(lhs - Math.log(fv))) <= TOLERANCE;
}

/** PDURATION(rate, present-value, future-value). */
export function pduration(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const values = numbers(args, context);
  if (!Array.isArray(values)) return values;
  const [rate, pv, fv] = values as number[];
  if (!(pv! > 0 && fv! > 0 && rate! > -1 && rate !== 0)) return open('domain');
  // NPER(rate, 0, -pv, fv): ln((0 - fv*rate)/(0 - pv*rate))/ln(1+rate) = ln(fv/pv)/ln(1+rate).
  const direct = nper([rate!, 0, -pv!, fv!, 0]);
  const n =
    typeof direct === 'number' && Number.isFinite(direct)
      ? direct
      : (Math.log(fv!) - Math.log(pv!)) / Math.log1p(rate!);
  if (!Number.isFinite(n)) return open('range');
  return holds(rate!, n, pv!, fv!) ? numberResult(n) : open('residual');
}

/** RRI(periods, present-value, future-value). */
export function rri(args: readonly FunctionArg[], context: FunctionContext): Outcome {
  const values = numbers(args, context);
  if (!Array.isArray(values)) return values;
  const [n, pv, fv] = values as number[];
  if (!(n! > 0 && pv! > 0 && fv! > 0)) return open('domain');
  const rate = compoundReturn(n!, pv!, fv!);
  if (!Number.isFinite(rate)) return open('range');
  // A rate of -1 has no growth to check: only a future value that underflows reaches it.
  if (!(rate > -1)) return open('range');
  return holds(rate, n!, pv!, fv!) ? numberResult(rate) : open('residual');
}
