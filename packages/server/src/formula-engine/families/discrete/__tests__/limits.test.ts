/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The entries of the discrete family, and the work that each call counts on the run counter.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { calc, value } from './harness';

const NAMES = [
  'BINOMDIST',
  'CRITBINOM',
  'EXPONDIST',
  'HYPGEOMDIST',
  'NEGBINOMDIST',
  'POISSON',
  'WEIBULL',
];

describe('the entries of the family', () => {
  test('one entry for each name of the standard, and no other', () => {
    expect([...entries().keys()].sort()).toEqual(NAMES);
  });

  test('the legacy map excludes extension names', () => {
    for (const name of [
      'BINOM.DIST',
      'BINOM.DIST.RANGE',
      'BINOM.INV',
      'EXPON.DIST',
      'HYPGEOM.DIST',
      'NEGBINOM.DIST',
      'POISSON.DIST',
      'WEIBULL.DIST',
    ]) {
      expect(entries().has(name)).toBe(false);
      expect(value(`_xlfn.${name}(1,2,0.5,FALSE)`)).toBe(`function-not-calculated ${name}`);
    }
  });

  test('a call with too few, too many or empty arguments is not calculated', () => {
    expect(value('BINOMDIST(1,2,0.5)')).toBe('function-not-calculated BINOMDIST');
    expect(value('BINOMDIST(1,2,0.5,FALSE,1)')).toBe('function-not-calculated BINOMDIST');
    expect(value('BINOMDIST(1,2,0.5,)')).toBe('function-not-calculated BINOMDIST');
    expect(value('POISSON(,1,FALSE)')).toBe('function-not-calculated POISSON');
    expect(value('WEIBULL(1,1,,TRUE)')).toBe('function-not-calculated WEIBULL');
  });

  test('the other functions of the engine stay in the evaluation', () => {
    expect(value('SUM(BINOMDIST(1,2,0.5,FALSE),POISSON(0,1,TRUE)*0)')).toBe('0.5');
    expect(value('IFERROR(BINOMDIST(3,2,0.5,FALSE),"none")')).toBe('"none"');
    expect(value('IF(TRUE,1,CRITBINOM(G1,0.5,0.5))')).toBe('1');
    expect(calc('IF(TRUE,1,CRITBINOM(G1,0.5,0.5))').inputs).toEqual([]);
  });
});

describe('the work of a call', () => {
  test('a text argument counts its code units', () => {
    const number = calc('BINOMDIST(1,2,0.5,FALSE)').steps;
    const text = calc('BINOMDIST("1","00000000000002",0.5,FALSE)').steps;
    expect(text - number).toBeGreaterThanOrEqual(15);
  });

  test('a cumulative sum counts each term it adds', () => {
    const few = calc('BINOMDIST(2,10,0.5,TRUE)').steps;
    const many = calc('BINOMDIST(480,1000,0.5,TRUE)').steps;
    expect(many - few).toBeGreaterThan(100);
    expect(calc('POISSON(900,1000,TRUE)').steps - calc('POISSON(2,5,TRUE)').steps).toBeGreaterThan(
      100
    );
  });

  test('a sum stops when the rest of its tail cannot change it', () => {
    // From x = 10 down, the terms of b(·; 10⁶, 1/2) fall below 2⁻⁵⁴ of the sum at once.
    expect(calc('BINOMDIST(10,1000000,0.5,TRUE)').steps).toBeLessThan(60);
    expect(calc('POISSON(5,1E6,TRUE)').steps).toBeLessThan(60);
    expect(value('POISSON(5,1E6,TRUE)')).toBe('0');
  });

  test('a call whose terms pass the step cap reaches the cap', () => {
    expect(value('BINOMDIST(5E14,1E15,0.5,TRUE)')).toBe('limit');
    expect(value('CRITBINOM(1E15,0.5,0.4)')).toBe('limit');
    expect(value('POISSON(1E12,1E12,TRUE)')).toBe('limit');
    const capped = calc('BINOMDIST(480,1000,0.5,TRUE)', { limits: { maxRunSteps: 50 } });
    expect(capped.value).toBe('limit');
    const inverse = calc('CRITBINOM(1000000,0.3,0.95)', { limits: { maxRunSteps: 500 } });
    expect(inverse.value).toBe('limit');
  });

  test('a mass and a continuous distribution take a fixed number of steps', () => {
    const small = calc('BINOMDIST(5,10,0.3,FALSE)').steps;
    expect(calc('BINOMDIST(3E14,1E15,0.3,FALSE)').steps).toBeLessThan(small + 30);
    expect(calc('WEIBULL(1E300,2,1E-300,FALSE)').steps).toBe(calc('WEIBULL(1,2,3,FALSE)').steps);
    expect(calc('EXPONDIST(1E300,1,TRUE)').steps).toBe(calc('EXPONDIST(1,1,TRUE)').steps);
  });
});
