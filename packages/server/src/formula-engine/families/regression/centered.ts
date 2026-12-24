/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.7.17, 18.17.7.89, 18.17.7.188, 18.17.7.292 and 18.17.7.338.
// A double is an integer in units of 2^-1074, so the sums of the powers of the
// numbers are exact integers. They give n^k times each centered moment with no
// second pass over the numbers. No intermediate mean needs to be representable.
// The scale cancels in skew and kurtosis. A centered sum of squares is 0 only
// when all numbers are equal.
import { errorValue, numberResult } from '../../../formula/formula-values';
import type { RunCounter } from '../../engine-limits';
import { coefficient, deviation, Moments, ratio, rounded } from '../reductions/binary';
import { notCalculated, Sample, type Tally } from './values';

/** A variance or a standard deviation: one step for each number, its square included. */
export const spread =
  (lost: 0 | 1, root: boolean) =>
  (counter: RunCounter): Tally => {
    const moments = new Moments();
    return {
      add(x) {
        counter.step();
        moments.add(x, true);
      },
      value: () =>
        moments.count <= lost
          ? errorValue('#DIV/0!')
          : numberResult(moments.spread(lost === 1, root)),
    };
  };

/** DEVSQ: the sum of the squared deviations. */
export function devsq(counter: RunCounter): Tally {
  const moments = new Moments();
  return {
    add(x) {
      counter.step();
      moments.add(x, true);
    },
    value: () =>
      moments.count === 0
        ? notCalculated('DEVSQ')
        : numberResult(rounded(moments.centered, BigInt(moments.count), 2148)),
  };
}

/** AVEDEV: the mean of the absolute deviations. It needs the mean first, so it keeps the list. */
export function avedev(counter: RunCounter): Tally {
  const sample = new Sample(counter);
  let sum = 0n;
  return {
    add(x) {
      sample.add(x);
      sum += coefficient(x);
    },
    value() {
      if (sample.size === 0) return notCalculated('AVEDEV');
      const n = BigInt(sample.size);
      let absolute = 0n;
      for (const x of sample.pass()) {
        const difference = n * coefficient(x) - sum;
        absolute += difference < 0n ? -difference : difference;
      }
      return numberResult(rounded(absolute, n * n));
    },
  };
}

/** The sums of the powers of the numbers: one step for each power above the first. */
class Powers {
  n = 0n;
  private first = 0n;
  private second = 0n;
  private third = 0n;
  private fourth = 0n;

  constructor(
    private readonly counter: RunCounter,
    private readonly top: 3 | 4
  ) {}

  add(x: number): void {
    this.counter.step(this.top - 1);
    const value = coefficient(x);
    const square = value * value;
    this.n += 1n;
    this.first += value;
    this.second += square;
    this.third += square * value;
    if (this.top === 4) this.fourth += square * square;
  }

  /** The sum of `(n x - sum)^2`. */
  squares(): bigint {
    const { n, first, second } = this;
    return n * (n * second - first * first);
  }

  /** The sum of `(n x - sum)^3`. */
  cubes(): bigint {
    const { n, first, second, third } = this;
    return n * (n * (n * third - 3n * first * second) + 2n * first * first * first);
  }

  /** The sum of `(n x - sum)^4`. */
  fourths(): bigint {
    const { n, first, second, third, fourth } = this;
    const square = first * first;
    return (
      n *
      (n * (n * (n * fourth - 4n * first * third) + 6n * square * second) - 3n * square * square)
    );
  }
}

export function kurt(counter: RunCounter): Tally {
  const powers = new Powers(counter, 4);
  return {
    add: (x) => powers.add(x),
    value() {
      const { n } = powers;
      const squares = powers.squares();
      if (n < 4n || squares === 0n) return notCalculated('KURT');
      const squared = squares * squares;
      return numberResult(
        ratio(
          n * (n + 1n) * (n - 1n) * powers.fourths() - 3n * (n - 1n) * (n - 1n) * squared,
          (n - 2n) * (n - 3n) * squared
        )
      );
    },
  };
}

/** SKEW, or its population form with the divisor `n` in each moment. */
export const skew =
  (name: string, population: boolean) =>
  (counter: RunCounter): Tally => {
    const powers = new Powers(counter, 3);
    return {
      add: (x) => powers.add(x),
      value() {
        const { n } = powers;
        const squares = powers.squares();
        if ((!population && n < 3n) || squares === 0n) return notCalculated(name);
        const cubes = powers.cubes();
        const weight = population ? n : n * n * (n - 1n);
        const divisor = population ? 1n : (n - 2n) * (n - 2n);
        const magnitude = deviation(
          (weight * cubes * cubes) << 2148n,
          divisor * squares * squares * squares
        );
        return numberResult(cubes < 0n ? -magnitude : magnitude);
      },
    };
  };
