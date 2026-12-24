/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HYPGEOM.DIST, NEGBINOM.DIST and POISSON.DIST by the signatures of `profile.ts`. Each expected
// number is exact, or comes from exact fractions or 60-digit decimals; the equality cases
// compare a call with the subclause function that its signature names.
import { describe, expect, test } from 'bun:test';
import { near, refused, value } from './harness';

describe('HYPGEOM.DIST: HYPGEOMDIST (18.17.7.146) and its cumulative sum', () => {
  test('the mass is HYPGEOMDIST on a grid of arguments', () => {
    const different: string[] = [];
    for (const [n, m, total] of [
      [4, 8, 20],
      [8, 5, 10],
      [100, 500, 1000],
      [3000, 40000, 100000],
    ] as const)
      for (const x of [0, 1, 3, 4, 5, 50, 1200])
        if (
          value(`HYPGEOM.DIST(${x},${n},${m},${total},FALSE)`) !==
          value(`HYPGEOMDIST(${x},${n},${m},${total})`)
        )
          different.push(`${x},${n},${m},${total}`);
    expect(different).toEqual([]);
  });

  test('the example of the subclause and cumulative sums of exact fractions', () => {
    near('HYPGEOM.DIST(1,4,8,20,FALSE)', 0.3632610939112487);
    near('HYPGEOM.DIST(1,4,8,20,TRUE)', 0.46542827657378744);
    near('HYPGEOM.DIST(50,100,500,1000,TRUE)', 0.5419460460464065);
    near('HYPGEOM.DIST(60,100,500,1000,TRUE)', 0.9867738661204395);
    near('HYPGEOM.DIST(30,100,500,1000,TRUE)', 1.6067549219057593e-5, 1e-12);
  });

  test('the support starts above 0: max(0, n - N + M)', () => {
    // 8 of 10 with 5 successes: at least 3 successes in the sample.
    near('HYPGEOM.DIST(3,8,5,10,TRUE)', 0.2222222222222222);
    near('HYPGEOM.DIST(4,8,5,10,TRUE)', 0.7777777777777778);
    expect(value('HYPGEOM.DIST(5,8,5,10,TRUE)')).toBe('1');
    expect(value('HYPGEOM.DIST(2,8,5,10,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(4,4,8,20,TRUE)')).toBe('1');
  });

  test('truncation, conversion and each condition of HYPGEOMDIST', () => {
    near('HYPGEOM.DIST(1.9,4.9,8.9,20.9,TRUE)', 0.46542827657378744);
    expect(value('HYPGEOM.DIST(-1,4,8,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(5,4,8,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(1,0,8,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(1,21,8,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(0,4,0,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(1,4,21,20,TRUE)')).toBe('#NUM!');
    expect(value('HYPGEOM.DIST(1,4,8,20,Z4)')).toBe('text-conversion');
    expect(value('HYPGEOM.DIST(Z5,4,8,1/0,TRUE)')).toBe('#N/A');
    expect(value('HYPGEOM.DIST(Z3,Y3,8,20,Z1)')).toBe(value('HYPGEOMDIST(2,3,8,20)'));
    expect(value('HYPGEOM.DIST(1,4,8,1E16,TRUE)')).toBe(refused('HYPGEOM.DIST'));
  });
});

describe('NEGBINOM.DIST: NEGBINOMDIST (18.17.7.225) and its cumulative sum', () => {
  test('the mass is NEGBINOMDIST on a grid of arguments', () => {
    const different: string[] = [];
    for (const r of [1, 3, 10, 200])
      for (const x of [0, 1, 6, 1000])
        for (const p of ['0.001', '0.2', '0.5', '0.95'])
          if (
            value(`NEGBINOM.DIST(${x},${r},${p},FALSE)`) !== value(`NEGBINOMDIST(${x},${r},${p})`)
          )
            different.push(`${x},${r},${p}`);
    expect(different).toEqual([]);
  });

  test('the example of the subclause and cumulative sums of exact fractions', () => {
    expect(value('NEGBINOM.DIST(6,10,0.5,FALSE)')).toBe('0.0763702392578125');
    near('NEGBINOM.DIST(6,10,0.5,TRUE)', 0.2272491455078125);
    near('NEGBINOM.DIST(10,5,0.25,TRUE)', 0.3135140584781766);
    near('NEGBINOM.DIST(1000,50,0.05,TRUE)', 0.6580691345537526, 1e-12);
    near('NEGBINOM.DIST(0,3,0.2,TRUE)', 0.008);
    // One success: P(X <= x) = 1 - q^(x + 1).
    near('NEGBINOM.DIST(4,1,0.5,TRUE)', 0.96875);
  });

  test('truncation and each condition of NEGBINOMDIST', () => {
    near('NEGBINOM.DIST(6.9,10.9,0.5,TRUE)', 0.2272491455078125);
    expect(value('NEGBINOM.DIST(-1,10,0.5,TRUE)')).toBe('#NUM!');
    expect(value('NEGBINOM.DIST(6,0.9,0.5,TRUE)')).toBe('#NUM!');
    expect(value('NEGBINOM.DIST(6,10,0,TRUE)')).toBe('#NUM!');
    expect(value('NEGBINOM.DIST(6,10,1,TRUE)')).toBe('#NUM!');
    expect(value('NEGBINOM.DIST(6,10,Z4,TRUE)')).toBe('#VALUE!');
    // 9.1E15 + 10 is above 2^53 - 1; 9E15 + 10 is not, and its tail is 1.
    expect(value('NEGBINOM.DIST(9.1E15,10,0.5,TRUE)')).toBe(refused('NEGBINOM.DIST'));
    expect(value('NEGBINOM.DIST(9E15,10,0.5,TRUE)')).toBe('1');
    // x itself is below 2^53 - 1, x + r is not.
    expect(value('NEGBINOM.DIST(9007199254740990,10,0.5,TRUE)')).toBe(refused('NEGBINOM.DIST'));
  });
});

describe('POISSON.DIST: POISSON (18.17.7.254)', () => {
  test('the same value as POISSON on a grid of arguments', () => {
    const different: string[] = [];
    for (const x of [0, 1, 2, 10, 100, 1000])
      for (const mean of ['0.001', '0.5', '5', '99.5', '1E6'])
        for (const c of ['FALSE', 'TRUE']) {
          const args = `${x},${mean},${c}`;
          if (value(`POISSON.DIST(${args})`) !== value(`POISSON(${args})`)) different.push(args);
        }
    expect(different).toEqual([]);
  });

  test('values and each condition', () => {
    near('POISSON.DIST(2,5,TRUE)', 0.12465201948308115);
    expect(value('POISSON.DIST(0,5,FALSE)')).toBe(value('POISSON(0,5,FALSE)'));
    expect(value('POISSON.DIST(-1,5,TRUE)')).toBe('#NUM!');
    expect(value('POISSON.DIST(1,0,TRUE)')).toBe('#NUM!');
    expect(value('POISSON.DIST(1,5,Z4)')).toBe('text-conversion');
    expect(value('POISSON.DIST(1E16,5,TRUE)')).toBe(refused('POISSON.DIST'));
  });
});

test('a count that is not a definite integer refuses each call with its name', () => {
  // 0.57*100 is 56.99999999999999, and 57 at 15 significant digits.
  for (const [name, args] of [
    ['BINOM.DIST', '0.57*100,100,0.5,TRUE'],
    ['BINOM.DIST.RANGE', '100,0.5,50,0.57*100'],
    ['BINOM.INV', '0.57*100,0.5,0.5'],
    ['HYPGEOM.DIST', '1,4,8,0.57*100,TRUE'],
    ['NEGBINOM.DIST', '0.57*100,10,0.5,TRUE'],
    ['POISSON.DIST', '0.57*100,50,TRUE'],
  ] as const)
    expect(value(`${name}(${args})`)).toBe(refused(name));
});
