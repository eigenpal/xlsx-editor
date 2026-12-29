/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// BINOM.DIST, BINOM.INV and BINOM.DIST.RANGE by the signatures of `profile.ts`. Each expected
// number is exact, or comes from exact fractions; the equality cases compare a call with the
// subclause function that its signature names.
import { describe, expect, test } from 'bun:test';
import { near, refused, value } from './harness';

const COUNTS = [0, 1, 3, 7, 10];
const PROBABILITIES = ['0', '0.001', '0.3', '0.5', '0.97', '1'];

describe('BINOM.DIST: BINOMDIST (18.17.7.32)', () => {
  test('the same value as BINOMDIST on a grid of arguments', () => {
    const different: string[] = [];
    for (const n of [0, 1, 10, 57, 1000])
      for (const x of COUNTS)
        for (const p of PROBABILITIES)
          for (const c of ['FALSE', 'TRUE']) {
            const args = `${x},${n},${p},${c}`;
            if (value(`BINOM.DIST(${args})`) !== value(`BINOMDIST(${args})`)) different.push(args);
          }
    expect(different).toEqual([]);
  });

  test('values, truncation, conversion and each condition', () => {
    expect(value('BINOM.DIST(6,10,0.5,FALSE)')).toBe('0.205078125');
    expect(value('BINOM.DIST(6,10,0.5,TRUE)')).toBe('0.828125');
    near('BINOM.DIST(3,10,0.3,TRUE)', 0.6496107184);
    expect(value('BINOM.DIST(1.9,2.9,0.5,FALSE)')).toBe('0.5');
    expect(value('BINOM.DIST(Z3,4,0.5,Z2)')).toBe('0.6875');
    expect(value('BINOM.DIST(-1,10,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOM.DIST(11,10,0.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOM.DIST(1,10,1.5,FALSE)')).toBe('#NUM!');
    expect(value('BINOM.DIST(1,10,0.5,Z4)')).toBe('text-conversion');
    expect(value('BINOM.DIST(Z4,10,0.5,FALSE)')).toBe('#VALUE!');
    expect(value('BINOM.DIST(Z5,10,1/0,FALSE)')).toBe('#N/A');
    expect(value('BINOM.DIST(1,1E16,0.5,TRUE)')).toBe(refused('BINOM.DIST'));
  });
});

describe('BINOM.INV: CRITBINOM (18.17.7.64)', () => {
  test('the same value as CRITBINOM on a grid of arguments', () => {
    const different: string[] = [];
    for (const n of [0, 1, 10, 57, 1000])
      for (const p of PROBABILITIES)
        for (const a of ['0', '1E-12', '0.05', '0.5', '0.75', '0.999999', '1']) {
          const args = `${n},${p},${a}`;
          if (value(`BINOM.INV(${args})`) !== value(`CRITBINOM(${args})`)) different.push(args);
        }
    expect(different).toEqual([]);
  });

  test('values and each condition', () => {
    // P(X <= 3) = 176/1024, P(X <= 4) = 386/1024 and P(X <= 5) = 638/1024 for 10 trials of 0.5.
    expect(value('BINOM.INV(10,0.5,0.5)')).toBe('5');
    expect(value('BINOM.INV(10,0.5,0.377)')).toBe('5');
    expect(value('BINOM.INV(10,0.5,0.376953125)')).toBe('4');
    expect(value('BINOM.INV(10,0.5,0.172)')).toBe('4');
    expect(value('BINOM.INV(10,0.5,0.171875)')).toBe('3');
    expect(value('BINOM.INV(-1,0.5,0.5)')).toBe('#NUM!');
    expect(value('BINOM.INV(10,1.1,0.5)')).toBe('#NUM!');
    expect(value('BINOM.INV(10,0.5,1.1)')).toBe('#NUM!');
    expect(value('BINOM.INV(10.5,0.5,0.5)')).toBe(refused('BINOM.INV'));
    expect(value('BINOM.INV(1E16,0.5,0.5)')).toBe(refused('BINOM.INV'));
  });
});

describe('BINOM.DIST.RANGE: a sum of masses of BINOMDIST', () => {
  test('one count is the mass of BINOMDIST', () => {
    for (const args of ['60,0.75,48', '10,0.5,0', '10,0.5,10', '1000,0.3,300', '1E15,0.5,5E14']) {
      const [n, p, x] = args.split(',');
      expect(value(`BINOM.DIST.RANGE(${args})`)).toBe(value(`BINOMDIST(${x},${n},${p},FALSE)`));
      expect(value(`BINOM.DIST.RANGE(${args},${x})`)).toBe(
        value(`BINOMDIST(${x},${n},${p},FALSE)`)
      );
    }
    near('BINOM.DIST.RANGE(60,0.75,48)', 0.0839749674290475);
  });

  test('sums of exact fractions', () => {
    near('BINOM.DIST.RANGE(60,0.75,45,50)', 0.5236297934718872);
    near('BINOM.DIST.RANGE(10,0.3,2,4)', 0.7004233215);
    near('BINOM.DIST.RANGE(1000,0.5,400,600)', 0.9999999998198318);
    near('BINOM.DIST.RANGE(1000,0.5,480,520)', 0.8052336715382346);
    near('BINOM.DIST.RANGE(100,0.01,5,100)', 0.003432321587754515, 1e-12);
    // A far tail: every term is below the mode, and the sum keeps its relative precision.
    near('BINOM.DIST.RANGE(1000,0.5,0,100)', 6.701717790006296e-162, 1e-12);
    near('BINOM.DIST.RANGE(1000,0.5,900,1000)', 6.701717790006296e-162, 1e-12);
    expect(value('BINOM.DIST.RANGE(10,0.5,0,10)')).toBe('1');
    // 1 - 0.3^37 and 1 - 0.1^100 are 1 as doubles; the sums of their terms round above 1.
    expect(value('BINOM.DIST.RANGE(37,0.3,0,36)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(100,0.9,1,100)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(0,0.5,0,0)')).toBe('1');
  });

  test('the cumulative sum agrees with BINOMDIST', () => {
    for (const [n, p, x] of [
      [1000, 0.3, 280],
      [1000, 0.3, 320],
      [57, 0.97, 50],
      [200, 0.001, 2],
    ] as const) {
      const range = Number(value(`BINOM.DIST.RANGE(${n},${p},0,${x})`));
      const tail = Number(value(`BINOMDIST(${x},${n},${p},TRUE)`));
      expect(Math.abs(range - tail)).toBeLessThanOrEqual(4e-15 * tail);
    }
  });

  test('the probabilities 0 and 1', () => {
    expect(value('BINOM.DIST.RANGE(5,0,0)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(5,0,0,3)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(5,0,1,3)')).toBe('0');
    expect(value('BINOM.DIST.RANGE(5,1,5)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(5,1,2,5)')).toBe('1');
    expect(value('BINOM.DIST.RANGE(5,1,2,4)')).toBe('0');
  });

  test('truncation, conversion and each condition of the signature', () => {
    near('BINOM.DIST.RANGE(10.9,0.3,2.5,4.9)', 0.7004233215);
    expect(value('BINOM.DIST.RANGE(Y3,0.5,Z3)')).toBe('0.375');
    expect(value('BINOM.DIST.RANGE(10,0.5,-1)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,0.5,11)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,0.5,5,4)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,0.5,5,11)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,-0.1,5)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,1.1,5)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(-1,0.5,0)')).toBe('#NUM!');
    expect(value('BINOM.DIST.RANGE(10,Z4,5)')).toBe('#VALUE!');
    expect(value('BINOM.DIST.RANGE(10,0.5,Z5,1/0)')).toBe('#N/A');
    expect(value('BINOM.DIST.RANGE(1E16,0.5,0,1)')).toBe(refused('BINOM.DIST.RANGE'));
  });
});
