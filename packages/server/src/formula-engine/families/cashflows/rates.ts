/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rate and price conversions of the cash flow family: DOLLARDE (ECMA-376 Part 1, 18.17.7.95),
// DOLLARFR (18.17.7.96), EFFECT (18.17.7.106) and NOMINAL (18.17.7.228).
//
// - EFFECT = (1 + nominal/npery)^npery - 1, and NOMINAL its inverse, with npery truncated. Both
//   subclauses give #NUM! for a rate at most 0 and for npery below 1. The record gives a value
//   (EFFECT(0,2) is 0) or #VALUE! there: open. The powers come from `log1p` and `expm1`.
// - DOLLARDE: m.n gives m + (0.n * 10^x)/fraction, with x the base 10 logarithm of fraction
//   rounded up. DOLLARFR is its inverse: m + (0.n * fraction)/10^x, which also gives the example
//   DOLLARFR(1.5,3) = 1.15. The record truncates fraction (16.9 acts as 16). Both subclauses give
//   #DIV/0! for fraction 0 and #NUM! below 0, and the record gives #VALUE!: open. A negative price
//   has no evidence: open.
// - DOLLARDE and DOLLARFR with a fraction of 10, 100 and so on: 18.17.7.95 scales by "the number of
//   digits in fraction", which is 2 for 10, and also by the base 10 logarithm rounded up, which is
//   1. 18.17.7.96 names the digits only. So DOLLARFR(1.5,10) is 1.05 or 1.5, and no committed
//   case decides: open. For fraction 1 the record holds the logarithm.
import { open, type Calc } from './calc';

type Args = readonly (number | null)[];

/** EFFECT(nominal-rate, npery). */
export function effect([nominal, npery]: Args): Calc {
  const p = Math.trunc(npery!);
  if (nominal! <= 0 || p < 1) return open('domain');
  return Math.expm1(p * Math.log1p(nominal! / p));
}

/** NOMINAL(effect-rate, npery). */
export function nominal([effective, npery]: Args): Calc {
  const p = Math.trunc(npery!);
  if (effective! <= 0 || p < 1) return open('domain');
  return p * Math.expm1(Math.log1p(effective!) / p);
}

/**
 * 10^x for the smallest whole x with 10^x >= `fraction` (`fraction` >= 1). A loop of at most 309
 * steps, as a double is below 10^309; a logarithm can round a power of ten down.
 */
function scale(fraction: number): number {
  let p = 1;
  while (p < fraction) p *= 10;
  return p;
}

/** The checks of DOLLARDE and DOLLARFR: the whole fraction, or the open mode. */
function dollar(price: number, fraction: number) {
  const f = Math.trunc(fraction);
  if (f < 1) return open('fraction');
  if (price < 0) return open('fraction');
  if (f > 1 && scale(f) === f) return open('fraction');
  return f;
}

/** DOLLARDE(fractional-dollar, fraction). */
export function dollarde([price, fraction]: Args): Calc {
  const f = dollar(price!, fraction!);
  if (typeof f !== 'number') return f;
  const m = Math.trunc(price!);
  return m + ((price! - m) * scale(f)) / f;
}

/** DOLLARFR(decimal-dollar, fraction). */
export function dollarfr([price, fraction]: Args): Calc {
  const f = dollar(price!, fraction!);
  if (typeof f !== 'number') return f;
  const m = Math.trunc(price!);
  return m + ((price! - m) * f) / scale(f);
}
