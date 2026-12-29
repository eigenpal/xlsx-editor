/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// GAMMA.DIST, GAMMALN.PRECISE, EXPON.DIST and WEIBULL.DIST take the entries of GAMMADIST
// (18.17.7.131), GAMMALN (18.17.7.133), EXPONDIST (18.17.7.114) and WEIBULL (18.17.7.346). The
// expected values come from closed forms: P(3, 2) = 1 - 5 e^-2 with density e^-2 for shape 3 and
// scale 2 at 4; ln Γ(4) = ln 6; ln Γ(1/2) = ln √π; 1 - e^-2 and 10 e^-2; and the Weibull form
// 1 - exp(-(x/β)^α).
import { describe, expect, test } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import type { FunctionEntry } from '../../../functions/table';
import { alias } from '../aliases';
import { entries } from '../index';
import { near, value } from './eval';

describe('the entries', () => {
  test('hold the eight names', () => {
    expect([...entries().keys()]).toEqual([
      'BETA.DIST',
      'BETA.INV',
      'GAMMA',
      'GAMMA.INV',
      'GAMMA.DIST',
      'GAMMALN.PRECISE',
      'EXPON.DIST',
      'WEIBULL.DIST',
    ]);
    const shapes = [...entries().values()].map((e) => [e.min, e.max, e.empty]);
    expect(shapes).toEqual([
      [4, 6, 4],
      [3, 5, 3],
      [1, 1, undefined],
      [3, 3, undefined],
      [4, 4, undefined],
      [1, 1, undefined],
      [3, 3, undefined],
      [4, 4, undefined],
    ]);
  });

  test('the legacy names stay out of the map', () => {
    for (const name of ['GAMMADIST', 'BETADIST', 'EXPONDIST', 'WEIBULL', 'GAMMALN'])
      expect(entries().has(name)).toBe(false);
    expect(value('GAMMADIST(4,3,2,TRUE)')).toBe('function-not-calculated GAMMADIST');
  });

  test('an alias names the dotted function in a refusal', () => {
    const refusing: FunctionEntry = {
      min: 0,
      max: 0,
      kind: () => 'one',
      start: () => ({
        next: () => undefined,
        take: () => undefined,
        value: () => unsupported('function-not-calculated', 'OLD'),
      }),
    };
    const call = alias(refusing, 'OLD', 'NEW.NAME').start(0, {} as never);
    expect(call.value()).toEqual(unsupported('function-not-calculated', 'NEW.NAME'));
    const other = alias(refusing, 'ELSE', 'NEW.NAME').start(0, {} as never);
    expect(other.value()).toEqual(unsupported('function-not-calculated', 'OLD'));
  });
});

describe('GAMMA.DIST and GAMMALN.PRECISE', () => {
  test('match the closed forms', () => {
    // The legacy kernels of GAMMADIST: a series and exp of logarithms, each case allows 5e-15.
    near('GAMMA.DIST(4,3,2,TRUE)', 0.32332358381693654, 5e-15);
    near('GAMMA.DIST(4,3,2,FALSE)', 0.1353352832366127, 5e-15);
    near('GAMMALN.PRECISE(4)', 1.791759469228055, 5e-15);
    near('GAMMALN.PRECISE(0.5)', 0.5723649429247001, 5e-15);
    expect(value('GAMMALN.PRECISE(1)')).toBe('0');
  });

  test('ranges and conversions', () => {
    expect(value('GAMMA.DIST(-1,3,2,TRUE)')).toBe('#NUM!');
    expect(value('GAMMA.DIST(1,0,2,TRUE)')).toBe('#NUM!');
    expect(value('GAMMA.DIST(0,0.5,2,FALSE)')).toBe('#NUM!');
    expect(value('GAMMA.DIST(1,3,2,"x")')).toBe('text-conversion');
    expect(value('GAMMALN.PRECISE(0)')).toBe('#NUM!');
    expect(value('GAMMALN.PRECISE(Z4)')).toBe('#VALUE!');
    expect(value('GAMMALN.PRECISE(Z5)')).toBe('#N/A');
  });
});

describe('EXPON.DIST and WEIBULL.DIST', () => {
  test('match the closed forms', () => {
    near('EXPON.DIST(0.2,10,TRUE)', 0.8646647167633873, 1e-15);
    near('EXPON.DIST(0.2,10,FALSE)', 1.353352832366127, 1e-15);
    near('WEIBULL.DIST(105,20,100,TRUE)', 0.9295813900692768, 1e-15);
    near('WEIBULL.DIST(105,20,100,FALSE)', 0.03558886402450438, 1e-14);
    expect(value('WEIBULL.DIST(0,1,4,FALSE)')).toBe('0.25');
  });

  test('ranges and conversions', () => {
    expect(value('EXPON.DIST(-1,1,TRUE)')).toBe('#NUM!');
    expect(value('EXPON.DIST(1,0,TRUE)')).toBe('#NUM!');
    expect(value('WEIBULL.DIST(1,0,1,TRUE)')).toBe('#NUM!');
    expect(value('WEIBULL.DIST(0,0.5,1,FALSE)')).toBe('#NUM!');
    expect(value('EXPON.DIST(1,Z3,Z2)')).toBe(value('EXPON.DIST(1,2,TRUE)'));
    expect(value('WEIBULL.DIST(Z5,1,1,TRUE)')).toBe('#N/A');
  });
});
