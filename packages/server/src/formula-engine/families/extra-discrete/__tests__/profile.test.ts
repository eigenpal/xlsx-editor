/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The map and the profile of the extra discrete family: no entry calculates unless a trusted
// caller accepts the exact signature text of its function.
import { describe, expect, test } from 'bun:test';
import { entries, FUNCTIONS, profileOf, SIGNATURES } from '../index';
import { calc, refused, value } from './harness';

/** One call of each function, with valid arguments and a formula cell G1 that is not read. */
const CALLS: Readonly<Record<string, string>> = {
  'BINOM.DIST': 'BINOM.DIST(G1,10,0.5,FALSE)',
  'BINOM.DIST.RANGE': 'BINOM.DIST.RANGE(10,0.5,G1)',
  'BINOM.INV': 'BINOM.INV(10,0.5,G1)',
  'HYPGEOM.DIST': 'HYPGEOM.DIST(G1,4,8,20,FALSE)',
  'NEGBINOM.DIST': 'NEGBINOM.DIST(G1,10,0.5,FALSE)',
  'POISSON.DIST': 'POISSON.DIST(G1,5,TRUE)',
  PERMUTATIONA: 'PERMUTATIONA(G1,2)',
};

describe('extra discrete family: the map', () => {
  test('exactly the seven extension names, and none of the subclause names', () => {
    expect([...entries().keys()].sort()).toEqual([
      'BINOM.DIST',
      'BINOM.DIST.RANGE',
      'BINOM.INV',
      'HYPGEOM.DIST',
      'NEGBINOM.DIST',
      'PERMUTATIONA',
      'POISSON.DIST',
    ]);
    expect([...FUNCTIONS].sort() as string[]).toEqual([...entries().keys()].sort());
    for (const name of ['BINOMDIST', 'CRITBINOM', 'HYPGEOMDIST', 'NEGBINOMDIST', 'POISSON'])
      expect(entries().has(name)).toBe(false);
  });

  test('the signature texts are frozen', () => {
    expect(Object.isFrozen(SIGNATURES)).toBe(true);
    expect(Object.isFrozen(FUNCTIONS)).toBe(true);
  });
});

describe('extra discrete family: the profile', () => {
  test('without a profile, each call refuses before it evaluates an argument', () => {
    for (const [name, text] of Object.entries(CALLS)) {
      const run = calc(text, { profile: null });
      expect(run.value).toBe(refused(name));
      // G1 is a formula cell: a read would record it.
      expect(run.inputs).toEqual([]);
      // Only the call node itself counts.
      expect(run.steps).toBe(1);
    }
  });

  test('with every function accepted, each call reads its arguments', () => {
    for (const text of Object.values(CALLS)) {
      const run = calc(text);
      expect(run.inputs).toEqual(['G1']);
    }
  });

  test('a profile accepts only the names it lists, with the exact text', () => {
    const one = profileOf(['POISSON.DIST']);
    expect(value('POISSON.DIST(2,5,TRUE)', { profile: one })).toBe(value('POISSON(2,5,TRUE)'));
    expect(value('BINOM.DIST(1,2,0.5,FALSE)', { profile: one })).toBe(refused('BINOM.DIST'));
    const changed = {
      accepted: new Map([['POISSON.DIST', `${SIGNATURES['POISSON.DIST']} `]]),
    };
    expect(value('POISSON.DIST(2,5,TRUE)', { profile: changed })).toBe(refused('POISSON.DIST'));
    const lower = { accepted: new Map([['poisson.dist', SIGNATURES['POISSON.DIST']]]) };
    expect(value('POISSON.DIST(2,5,TRUE)', { profile: lower })).toBe(refused('POISSON.DIST'));
  });

  test('a saved prefix names the same entry (design D2)', () => {
    expect(value('_xlfn.BINOM.DIST(1,2,0.5,FALSE)')).toBe('0.5');
    expect(value('_xlfn.BINOM.DIST(1,2,0.5,FALSE)', { profile: null })).toBe(refused('BINOM.DIST'));
  });

  test('a call with too few, too many or empty arguments is not calculated', () => {
    expect(value('BINOM.DIST(1,2,0.5)')).toBe(refused('BINOM.DIST'));
    expect(value('BINOM.DIST(1,2,0.5,FALSE,1)')).toBe(refused('BINOM.DIST'));
    expect(value('BINOM.DIST.RANGE(10,0.5)')).toBe(refused('BINOM.DIST.RANGE'));
    expect(value('BINOM.DIST.RANGE(10,0.5,1,2,3)')).toBe(refused('BINOM.DIST.RANGE'));
    expect(value('BINOM.DIST.RANGE(10,0.5,1,)')).toBe(refused('BINOM.DIST.RANGE'));
    expect(value('HYPGEOM.DIST(1,4,8,20)')).toBe(refused('HYPGEOM.DIST'));
    expect(value('NEGBINOM.DIST(6,10,0.5)')).toBe(refused('NEGBINOM.DIST'));
    expect(value('POISSON.DIST(,5,TRUE)')).toBe(refused('POISSON.DIST'));
    expect(value('PERMUTATIONA(3)')).toBe(refused('PERMUTATIONA'));
    expect(value('PERMUTATIONA(3,2,1)')).toBe(refused('PERMUTATIONA'));
  });
});
