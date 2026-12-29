/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The step weights of exact integer arithmetic and of sorts, for the matrix and the sample
// functions. A step of a run is at least one cell that a range read examines
// (`engine-limits.ts`). Each weight below keeps the work of one step at or under the measured
// time of one such read, for numbers of every magnitude of a double. So the step cap of a run
// bounds the time of these functions as it bounds the time of a range read.
//
// - One step covers sixteen comparisons of two doubles, or sixteen moves of a kept value.
// - One step covers 1024 products of two 64-bit words. An integer operation also has a fixed
//   cost: it counts as 64 words more than it multiplies.
// - One rounding of an exact quotient is one step, and one more for each 2048 bits of the divisor.

/** The steps of `count` comparisons of two numbers, or moves of a kept value. */
export const lightSteps = (count: number): number => Math.ceil(count / 16);

/** The 64-bit words that hold an integer of `bits` bits: at least one. */
export const wordsOf = (bits: number): number => Math.max(1, Math.ceil(bits / 64));

/** The steps of `count` integer products, each of `left` by `right` words. */
export const productSteps = (count: number, left: number, right: number): number =>
  Math.ceil((count * (64 + left * right)) / 1024);

/** The steps of one rounding of an exact quotient with a divisor of `bits` bits. */
export const roundingSteps = (bits: number): number => 1 + Math.ceil(bits / 2048);

/** The bits of the magnitude of an integer, rounded up to a multiple of four. */
export function bitsOf(n: bigint): number {
  return n === 0n ? 0 : (n < 0n ? -n : n).toString(16).length * 4;
}

/** The exponent of the largest power of two that divides a nonzero integer. */
export const twosOf = (n: bigint): number => (n & -n).toString(2).length - 1;
