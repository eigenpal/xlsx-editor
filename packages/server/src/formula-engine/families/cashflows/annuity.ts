/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The annuity functions of the cash flow family: CUMIPMT (ECMA-376 Part 1, 18.17.7.72),
// CUMPRINC (18.17.7.73), FV (18.17.7.129), IPMT (18.17.7.172), ISPMT (18.17.7.184), NPER
// (18.17.7.235), PMT (18.17.7.253), PPMT (18.17.7.256), PV (18.17.7.263) and RATE (18.17.7.270).
//
// Each one solves the annuity relation of 18.17.7.263:
//   pv*(1+rate)^nper + pmt*(1+rate*type)*((1+rate)^nper - 1)/rate + fv = 0,
// or (pmt*nper) + pv + fv = 0 at rate 0. Compound growth comes from `log1p` and `expm1`.
//
// - Type, "truncated to integer": a type other than 0 or 1 gives #NUM! in each subclause, but the
//   record (`calc.ts`) gives a value (2 acts as 1 for PMT, PV, FV, NPER and RATE) or #VALUE! (CUMIPMT,
//   CUMPRINC). So such a type is open.
// - FV, CUMIPMT and CUMPRINC truncate nper, as their subclauses state. The others use it as given.
// - IPMT and PPMT: "per shall be in the range 1-nper". The subclauses give no error; the record
//   gives #VALUE! for per 0 and for per above nper. A per that is not whole has no evidence: open.
//   With type 1 the first payment is at the start, so it holds no interest (the record: 0).
// - CUMIPMT and CUMPRINC: the record gives #VALUE! where the subclause gives #NUM! (rate, nper or
//   pv at most 0; a start or an end below 1; a start after the end): open. An end after nper,
//   where the subclause is silent, is #VALUE! (the record). The sums are closed forms, so a period
//   count from a file is never a loop bound.
// - ISPMT has no formula in its subclause. The record holds pv*rate*(per/nper - 1) at every
//   measured point, also at per 0, outside the stated range 1-nper.
// - RATE has its rules in `annuity-rate.ts`.
import type { FunctionContext } from '../../functions/table';
import { component, futureValue, payment, periods, straightInterest } from './balance';
export { futureValue, payment } from './balance';
import { annuityRate } from './annuity-rate';
import { open, whole, type Calc } from './calc';

type Args = readonly (number | null)[];

/** A type argument, truncated, or open when it is neither 0 nor 1. Empty or omitted is 0. */
function timing(value: number | null | undefined): 0 | 1 | undefined {
  const t = Math.trunc(value ?? 0);
  return t === 0 || t === 1 ? t : undefined;
}

/** FV(rate, nper, pmt, [pv], [type]): 18.17.7.129. */
export function fv([rate, nper, pmt, pv, type]: Args, context: FunctionContext): Calc {
  const t = timing(type);
  if (t === undefined) return open('type');
  return futureValue(rate!, Math.trunc(nper!), pmt!, pv ?? 0, t, context.counter);
}

/** PV(rate, nper, pmt, [fv], [type]): 18.17.7.263. */
export function pv([rate, nper, pmt, fv, type]: Args, context: FunctionContext): Calc {
  const t = timing(type);
  if (t === undefined) return open('type');
  return futureValue(rate!, -nper!, -pmt!, fv ?? 0, t, context.counter);
}

/** PMT(rate, nper, pv, [fv], [type]): 18.17.7.253. nper 0 divides by zero: #NUM! (the record). */
export function pmt([rate, nper, pv, fv, type]: Args): Calc {
  const t = timing(type);
  if (t === undefined) return open('type');
  return payment(rate!, nper!, pv!, fv ?? 0, t);
}

/**
 * NPER(rate, pmt, pv, [fv], [type]): 18.17.7.235, the annuity relation solved for nper:
 * log((pmt*(1+rate*type) - fv*rate) / (pmt*(1+rate*type) + pv*rate)) / log(1+rate). A logarithm
 * of no real value, or a payment of 0 at rate 0, is #NUM! (the record).
 */
export function nper([rate, pmt, pv, fv, type]: Args): Calc {
  const t = timing(type);
  if (t === undefined) return open('type');
  return periods(rate!, pmt!, pv!, fv ?? 0, t);
}

/** The interest part of payment `per`, with the payment `p` (IPMT, type 0 or 1). */
function interest(rate: number, per: number, p: number, pv: number, type: 0 | 1): number {
  if (type === 0) return futureValue(rate, per - 1, p, pv, 0) * rate;
  // With payments at the start, the first payment holds no interest (the record).
  if (per === 1) return 0;
  return (futureValue(rate, per - 2, p, pv, 1) - p) * rate;
}

/** The checks of IPMT and PPMT, then the payment, or the outcome that stops. */
function periodic([rate, per, nper, pv, fv, type]: Args):
  Calc | { r: number; k: number; n: number; v: number; t: 0 | 1; p: number } {
  const t = timing(type);
  if (t === undefined) return open('type');
  if (!whole(per!)) return open('partial-period');
  if (per! < 1 || per! > nper!) return '#VALUE!';
  const p = payment(rate!, nper!, pv!, fv ?? 0, t);
  return { r: rate!, k: per!, n: nper!, v: pv!, t, p };
}

/** IPMT(rate, per, nper, pv, [fv], [type]): 18.17.7.172. */
export function ipmt(args: Args): Calc {
  const c = periodic(args);
  if (typeof c !== 'object' || 'kind' in c) return c;
  if (c.r > -1) return component(c.r, c.k, c.n, c.v, args[4] ?? 0, c.t, true);
  return interest(c.r, c.k, c.p, c.v, c.t);
}

/** PPMT(rate, per, nper, pv, [fv], [type]): 18.17.7.256, the payment less its interest. */
export function ppmt(args: Args): Calc {
  const c = periodic(args);
  if (typeof c !== 'object' || 'kind' in c) return c;
  if (c.r > -1) return component(c.r, c.k, c.n, c.v, args[4] ?? 0, c.t, false);
  return c.p - interest(c.r, c.k, c.p, c.v, c.t);
}

/**
 * The principal of payments `start` to `end` of a loan of `pv` over `n` periods at `rate`, with
 * the payment `p`. The principal of an ordinary payment grows by (1+rate) each period from
 * c = -pv*rate/((1+rate)^n - 1). With type 1 the first payment is all principal, and payment k
 * (k from 2) holds c*(1+rate)^(k-2). So the sum is a geometric series in closed form.
 */
function principal(
  rate: number,
  n: number,
  pv: number,
  start: number,
  end: number,
  t: 0 | 1,
  p: number
) {
  const l = Math.log1p(rate);
  const first = Math.max(start, 1 + t);
  const count = end - first + 1;
  const paidFirst = t === 1 && start === 1 ? p : 0;
  if (count <= 0) return paidFirst;
  const share = -Math.expm1(-count * l) / -Math.expm1(-n * l);
  const half = Math.exp(((end - t - n) * l) / 2);
  return paidFirst - pv * share * half * half;
}

/** The checks of CUMIPMT and CUMPRINC, then the payment, or the outcome that stops. */
function cumulative([rate, nper, pv, start, end, type]: Args):
  Calc | { r: number; n: number; v: number; s: number; e: number; t: 0 | 1; p: number } {
  const n = Math.trunc(nper!);
  const r = rate!;
  const t = timing(type);
  if (r <= 0 || n <= 0 || pv! <= 0) return open('domain');
  if (start! < 1 || end! < 1 || start! > end!) return open('period-order');
  if (t === undefined) return open('type');
  if (!whole(start!) || !whole(end!)) return open('partial-period');
  if (end! > n) return '#VALUE!';
  return { r, n, v: pv!, s: start!, e: end!, t, p: payment(r, n, pv!, 0, t) };
}

/** CUMPRINC(rate, nper, pv, start-period, end-period, type): 18.17.7.73. */
export function cumprinc(args: Args): Calc {
  const c = cumulative(args);
  if (typeof c !== 'object' || 'kind' in c) return c;
  return principal(c.r, c.n, c.v, c.s, c.e, c.t, c.p);
}

// The logarithm of (1-exp(-x))/x. Near zero its Taylor series avoids
// losing the small difference between the payment and the principal.
function logAverage(x: number) {
  if (x < 0.01) {
    const x2 = x * x;
    return -x / 2 + x2 * (1 / 24 + x2 * (-1 / 2880 + x2 / 181440));
  }
  return Math.log(-Math.expm1(-x) / x);
}

/** CUMIPMT, 18.17.7.72. The first advance payment has no interest. */
export function cumipmt(args: Args): Calc {
  const c = cumulative(args);
  if (typeof c !== 'object' || 'kind' in c) return c;
  const count = c.e - Math.max(c.s, 1 + c.t) + 1;
  if (count <= 0) return 0;
  if (c.t === 0 && c.e === 1) return -c.v * c.r;
  const l = Math.log1p(c.r);
  const last = (c.n - c.e + 1) * l;
  const average = count === 1 ? -last : -last + logAverage(count * l) - logAverage(l);
  return c.p * -Math.expm1(average) * count;
}

/** ISPMT(rate, per, nper, pv): 18.17.7.184, by the record. nper 0 is #NUM! (the record). */
export function ispmt([rate, per, nper, pv]: Args): Calc {
  return straightInterest(rate!, per!, nper!, pv!);
}

/** RATE(nper, pmt, pv, [fv], [type], [guess]): 18.17.7.270 (`annuity-rate.ts`). */
export function rate([nper, pmt, pv, fv, type, guess]: Args, context: FunctionContext): Calc {
  const t = timing(type);
  if (t === undefined) return open('type');
  return annuityRate(nper!, pmt!, pv!, fv ?? 0, t, guess, context);
}
