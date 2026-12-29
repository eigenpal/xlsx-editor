/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SUM (ECMA-376 Part 1, 18.17.7.306), SUMIF (18.17.7.307), AVERAGE (18.17.7.18) and the `+`
// operator (18.17.2.2) round after each addition. The `=` operator compares two numbers exactly.
// So each total here adds in the same order and rounds at the same points. A total that rounds
// once can be nearer to the decimal sum, but a cell that compares it with SUM then shows a false
// difference: 10.1, 20.2 and 0.7 give 30.999999999999996 by SUM, and 31 when rounded once.
// `writer-totals-agree.test.ts` compares the functions.

/** A number of magnitude 2^512 or more goes to the large part, times 2^-64. */
const LARGE = 2 ** 512;
const SCALE = 2 ** 64;

/** A sum and a mean in the order of the values, as SUM and AVERAGE calculate them. */
export class Total {
  sum = 0;
  count = 0;
  // A mean can be finite when its sum is not. Neither part can leave the double range.
  private large = 0;
  private small = 0;

  add(n: number): void {
    this.sum += n;
    this.count += 1;
    if (Math.abs(n) >= LARGE) this.large += n / SCALE;
    else this.small += n;
  }

  /** The mean of a count above 0. */
  mean(): number {
    if (Number.isFinite(this.sum)) return this.sum / this.count;
    return (this.large / this.count) * SCALE + this.small / this.count;
  }
}
