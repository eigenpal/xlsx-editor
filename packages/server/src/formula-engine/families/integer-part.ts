/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The one truncation of the function families: a number "truncated to an integer", as ECMA-376
// Part 1 states for COMBIN (18.17.7.44), CHOOSE (18.17.7.39), ISODD (18.17.7.183) and others.
//
// A double such as 4.35*100 is 434.99999999999994, and its decimal at 15 significant digits is 435.
// The standard does not say which of the two readings a truncation takes. Design D3 of
// `workbook-formulas` gives the 15-digit reading to ROUND only, and no committed case decides
// another function. So a truncation is definite only when both readings have one integer part.

/** `x` in its decimal form at 15 significant digits, as `ROUND` reads it (design D3). */
export function decimal15(x: number): number {
  return Number.isFinite(x) && x !== 0 ? Number(x.toPrecision(15)) : x;
}

/**
 * The integer part of `x`, or undefined when the two readings of `x` give different ones. The
 * caller refuses the call then. An integer is its own integer part.
 */
export function integerPart(x: number): number | undefined {
  const whole = Math.trunc(x);
  return Number.isInteger(x) || whole === Math.trunc(decimal15(x)) ? whole : undefined;
}
