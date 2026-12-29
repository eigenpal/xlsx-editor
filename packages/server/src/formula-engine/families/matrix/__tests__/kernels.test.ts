/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The matrix kernels on small trusted cases: the examples of ECMA-376 Part 1, 18.17.7.207,
// 18.17.7.215 and 18.17.7.217, closed forms written as literals, independent checks of a
// determinant and of an inverse with exact fractions, scaled and overflowing values, shapes, the
// charge of the work and the step cap.
import { describe, expect, test } from 'bun:test';
import { CapReached, RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { determinant, inverse, multiply, type Meter, type Rectangle } from '../kernels';
import { add, exact, mul, ratio, sub, type Ratio } from '../../extra-moments/__tests__/eval';

const m = (rows: readonly (readonly number[])[]): Rectangle<number> => ({
  rows: rows.length,
  cols: rows[0]!.length,
  items: rows.flat(),
});
/** A meter with no cap that counts its units. */
function counting(): Meter & { units: number } {
  return {
    units: 0,
    step(units = 1) {
      this.units += units;
    },
  };
}
const ok = <T>(outcome: { ok: boolean; value?: T; reason?: string }): T => {
  if (!outcome.ok) throw new Error(`kernel failed: ${outcome.reason}`);
  return outcome.value as T;
};
const near = (actual: readonly number[], expected: readonly number[], rel: number) => {
  expect(actual).toHaveLength(expected.length);
  actual.forEach((a, i) => {
    const e = expected[i]!;
    // An expected 0 takes the bound as an absolute distance.
    expect(Math.abs(a - e)).toBeLessThanOrEqual(e === 0 ? rel : rel * Math.abs(e));
  });
};

/** The double of an exact fraction, from a quotient of 70 bits or more. */
function double({ n, d }: Ratio): number {
  const length = (v: bigint) => v.toString(2).length;
  const shift = Math.max(0, 70 + length(d) - length(n));
  return (
    (Number((n << BigInt(shift)) / d) / 2 ** Math.floor(shift / 2)) * 2 ** -Math.ceil(shift / 2)
  );
}

const STATED = m([
  [3, 6, 1],
  [1, 1, 0],
  [3, 10, 2],
]);
const HILBERT = m([0, 1, 2, 3].map((i) => [0, 1, 2, 3].map((j) => 1 / (i + j + 1))));

describe('determinant', () => {
  test('the stated examples and integer matrices are exact', () => {
    expect(ok(determinant(STATED, counting()))).toBe(1);
    expect(
      ok(
        determinant(
          m([
            [3, 6],
            [1, 1],
          ]),
          counting()
        )
      )
    ).toBe(-3);
    expect(ok(determinant(m([[-7]]), counting()))).toBe(-7);
    // A Vandermonde matrix of 1, 2, 3 and 4: the product of the differences, 12.
    const vandermonde = m([1, 2, 3, 4].map((x) => [1, x, x * x, x * x * x]));
    expect(ok(determinant(vandermonde, counting()))).toBe(12);
    // Leading zeros need row exchanges, each of which changes the sign.
    expect(
      ok(
        determinant(
          m([
            [0, 1],
            [1, 0],
          ]),
          counting()
        )
      )
    ).toBe(-1);
    expect(
      ok(
        determinant(
          m([
            [0, 2, 1],
            [1, 0, 0],
            [0, 0, 3],
          ]),
          counting()
        )
      )
    ).toBe(-6);
  });

  test('a singular matrix gives 0, and a matrix that is not square is a shape failure', () => {
    for (const singular of [
      [
        [1, 2],
        [2, 4],
      ],
      [
        [0.5, 1],
        [1, 2],
      ],
      [
        [1, 2, 3],
        [0, 0, 0],
        [4, 5, 6],
      ],
    ])
      expect(ok(determinant(m(singular), counting()))).toBe(0);
    expect(
      determinant(
        m([
          [1, 2, 3],
          [4, 5, 6],
        ]),
        counting()
      )
    ).toEqual({ ok: false, reason: 'shape' });
  });

  test('fractions, scaled rows and a product past the range of each pivot', () => {
    near(
      [
        ok(
          determinant(
            m([
              [0.1, 0.2],
              [0.3, 0.4],
            ]),
            counting()
          )
        ),
      ],
      [-0.02],
      1e-15
    );
    // det(H4) = 1/6048000.
    near([ok(determinant(HILBERT, counting()))], [1 / 6_048_000], 1e-12);
    // The product of the pivots 1E-200, 1E-200, 1E+300, 1E+300 is 1E+200: no step underflows.
    const diagonal = (values: number[]) =>
      m(values.map((v, i) => values.map((_, j) => (i === j ? v : 0))));
    near([ok(determinant(diagonal([1e-200, 1e-200, 1e300, 1e300]), counting()))], [1e200], 1e-14);
    expect(determinant(diagonal([1e200, 1e200]), counting())).toEqual({
      ok: false,
      reason: 'non-finite',
    });
  });

  test('integers too large for exact elimination, and a result near the top of the range', () => {
    // H^2 is past 2^52, so the fraction-free path would round its numerators: scaled
    // elimination keeps the exact value, -114833546839215.
    const large = m([
      [49, 44264, -54896],
      [-18430, 38854, 7205],
      [-59076, 10995, 23104],
    ]);
    near([ok(determinant(large, counting()))], [-114833546839215], 1e-15);
    // 1.5E+154 * 1E+154 = 1.5E+308: finite, though 2^1024 alone is not.
    const top = m([
      [1.5e154, 0],
      [0, 1e154],
    ]);
    near([ok(determinant(top, counting()))], [1.5e308], 1e-15);
  });

  test('the work is charged first, and a cap stops it', () => {
    const meter = counting();
    determinant(STATED, meter);
    // 9 inputs, then one step for each of the 2 + 1 rows that an elimination step changes.
    expect(meter.units).toBe(12);
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 11 }));
    expect(() => determinant(STATED, counter)).toThrow(CapReached);
  });
});

describe('inverse', () => {
  test('the stated examples, checked against the exact inverse and by multiplication', () => {
    const x = ok(inverse(STATED, counting()));
    near(x.items, [2, -2, -1, -2, 3, 1, 7, -12, -3], 1e-15);
    const small = ok(
      inverse(
        m([
          [3, 6],
          [1, 1],
        ]),
        counting()
      )
    );
    near(small.items, [-1 / 3, 2, 1 / 3, -1], 1e-15);
    // An independent check: A times its inverse, by the product kernel, is the identity.
    near(ok(multiply(STATED, x, counting())).items, [1, 0, 0, 0, 1, 0, 0, 0, 1], 1e-15);
    near(ok(multiply(x, STATED, counting())).items, [1, 0, 0, 0, 1, 0, 0, 0, 1], 1e-15);
  });

  test('scaled rows and an ill-conditioned matrix keep their precision', () => {
    const scaled = ok(
      inverse(
        m([
          [1e300, 2e300],
          [3, 4],
        ]),
        counting()
      )
    );
    near(scaled.items, [-2e-300, 1, 1.5e-300, -0.5], 1e-14);
    // The inverse of H4 has integer items; H4 itself is rounded to doubles.
    const h = ok(inverse(HILBERT, counting()));
    near(
      h.items,
      [
        16, -120, 240, -140, -120, 1200, -2700, 1680, 240, -2700, 6480, -4200, -140, 1680, -4200,
        2800,
      ],
      1e-10
    );
    near(
      ok(multiply(HILBERT, h, counting())).items,
      [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1],
      1e-12
    );
  });

  test('a singular or non-square matrix is refused', () => {
    for (const singular of [
      [
        [1, 2],
        [2, 4],
      ],
      [
        [0, 0],
        [0, 0],
      ],
    ])
      expect(inverse(m(singular), counting())).toEqual({ ok: false, reason: 'singular' });
    // The inputs are adjacent doubles. The inverse has four exact integer entries.
    const p = 2 ** 52;
    expect(
      ok(
        inverse(
          m([
            [1, 1],
            [1, 1 + 1 / p],
          ]),
          counting()
        )
      ).items
    ).toEqual([p + 1, -p, -p, p]);
    expect(inverse(m([[1, 2]]), counting())).toEqual({ ok: false, reason: 'shape' });
    // 9 inputs, 2 rows in each of 3 elimination steps, and 2 steps to round each of 9 items.
    const meter = counting();
    inverse(STATED, meter);
    expect(meter.units).toBe(9 + 6 + 18);
    const counter = new RunCounter(resolveEngineLimits({ maxRunSteps: 32 }));
    expect(() => inverse(STATED, counter)).toThrow(CapReached);
  });
});

describe('multiply', () => {
  test('the stated example, shapes and a sum with cancellation', () => {
    const left = m([
      [3, 6, 1],
      [1, 1, 0],
    ]);
    const right = m([
      [5, 7],
      [4, 6],
      [2, 5],
    ]);
    expect(ok(multiply(left, right, counting()))).toEqual({
      rows: 2,
      cols: 2,
      items: [41, 62, 9, 13],
    });
    expect(multiply(left, left, counting())).toEqual({ ok: false, reason: 'shape' });
    // 1E16 + 1 - 1E16: a plain sum loses the 1.
    expect(ok(multiply(m([[1e16, 1, -1e16]]), m([[1], [1], [1]]), counting())).items).toEqual([1]);
    expect(multiply(m([[1e300, 1e300]]), m([[1e300], [1]]), counting())).toEqual({
      ok: false,
      reason: 'non-finite',
    });
  });

  test('the validation case of 256 by 256 is exact at every position, with exact work', () => {
    const n = 256;
    const left = m(
      Array.from({ length: n }, (_, i) => Array.from({ length: n }, (_, k) => i + 1 + k + 1))
    );
    const right = m(
      Array.from({ length: n }, (_, k) => Array.from({ length: n }, (_, j) => k + 1 + j + 1))
    );
    const meter = counting();
    const product = ok(multiply(left, right, meter));
    // One step for each input and output item, and one for each 1024 words of the products,
    // where a product of two small integers counts as 65 words.
    expect(meter.units).toBe(3 * n * n + n * Math.ceil((n * n * 65) / 1024));
    let wrong = 0;
    for (let i = 1; i <= n; i += 1)
      for (let j = 1; j <= n; j += 1)
        if (product.items[(i - 1) * n + j - 1] !== 256 * i * j + (i + j) * 32896 + 5625216)
          wrong += 1;
    expect(wrong).toBe(0);
    // The run counter of one formula stops it long before.
    const counter = new RunCounter(resolveEngineLimits());
    expect(() => multiply(left, right, counter)).toThrow(CapReached);
  });

  test('decimals of any magnitude equal the exact sum of products, rounded once', () => {
    const left = [0.1, 1e-200, -7.25, 1e200, 0.3, 5e-324];
    const right = [0.7, 1e190, 3.3, -1e-190, 1e15 + 0.5, 1e300];
    const sum = left.reduce((all, x, i) => add(all, mul(exact(x), exact(right[i]!))), ratio(0n));
    const product = multiply(m([left]), m(right.map((v) => [v])), counting());
    near(ok(product).items, [double(sum)], 2e-16);
  });
});

/** Pseudo-random matrices of one kind of number, with some zeros, so that rows change places. */
function random(n: number, seed: number, scale: (r: number) => number): Rectangle<number> {
  let state = seed;
  const next = () => (state = (state * 48271) % 2147483647) / 2147483647;
  const items = Array.from({ length: n * n }, () => (next() < 0.3 ? 0 : scale(next())));
  return { rows: n, cols: n, items };
}

/** The determinant by the expansion along the first row, in exact fractions. */
function expansion(rows: readonly (readonly Ratio[])[]): Ratio {
  if (rows.length === 0) return ratio(1n);
  return rows[0]!.reduce((sum, item, j) => {
    if (item.n === 0n) return sum;
    const minor = expansion(rows.slice(1).map((row) => row.filter((_, c) => c !== j)));
    return (j % 2 === 0 ? add : sub)(sum, mul(item, minor));
  }, ratio(0n));
}

describe('random matrices against exact fractions', () => {
  const kinds: ((r: number) => number)[] = [
    (r) => Math.round(r * 20 - 10),
    (r) => Math.round(r * 20000 - 10000) / 100,
    (r) => (r - 0.5) * 10 ** Math.round(r * 60 - 30),
  ];

  test('the determinant, and each item of the inverse, are rounded once', () => {
    let singular = 0;
    let exchanged = 0;
    for (let i = 0; i < 90; i += 1) {
      const n = 1 + (i % 5);
      const a = random(n, 1000 + i * 37, kinds[i % 3]!);
      const rows = Array.from({ length: n }, (_, r) =>
        a.items.slice(r * n, (r + 1) * n).map(exact)
      );
      const det = expansion(rows);
      near([ok(determinant(a, counting()))], [double(det)], 2e-16);
      const x = inverse(a, counting());
      if (det.n === 0n) {
        singular += 1;
        expect(x).toEqual({ ok: false, reason: 'singular' });
        continue;
      }
      if (a.items[0] === 0) exchanged += 1;
      // Item (r, c) of the inverse is the cofactor of (c, r) divided by the determinant.
      ok(x).items.forEach((item, at) => {
        const [r, c] = [Math.floor(at / n), at % n];
        const minor = rows.filter((_, k) => k !== c).map((line) => line.filter((_, k) => k !== r));
        const cofactor = mul(expansion(minor), ratio((r + c) % 2 === 0 ? 1n : -1n));
        near([item], [double(ratio(cofactor.n * det.d, cofactor.d * det.n))], 2e-16);
      });
    }
    expect(singular).toBeGreaterThan(5);
    expect(exchanged).toBeGreaterThan(5);
  });
});

describe('the work of large matrices', () => {
  const cents = (n: number) => random(n, 99, (r) => Math.round(r * 100000) / 100);
  const steps = (kernel: (m: Rectangle<number>, meter: Meter) => unknown, n: number) => {
    const meter = counting();
    kernel(cents(n), meter);
    return meter.units;
  };

  test('two-decimal matrices of ordinary sizes stay within a share of one run', () => {
    // One run has 200,000 steps (`MAX_RUN_STEPS`).
    expect(steps(determinant, 50)).toBeLessThan(25_000);
    expect(steps(inverse, 30)).toBeLessThan(20_000);
    expect(steps((a, meter) => multiply(a, a, meter), 60)).toBeLessThan(50_000);
  });

  test('longer integers and larger matrices count more', () => {
    const ints = counting();
    inverse(
      random(20, 7, (r) => Math.round(r * 9)),
      ints
    );
    expect(steps(inverse, 20)).toBeGreaterThan(ints.units);
    expect(steps(inverse, 40)).toBeGreaterThan(8 * steps(inverse, 20));
  });
});
