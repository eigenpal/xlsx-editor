/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The entries of the normal family as the connected functions of `evaluateTree`.
import { describe, expect, test } from 'bun:test';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { evalNormal, near, value } from './normal-eval';

/** The names with a subclause of ECMA-376 Part 1, 18.17.7. */
const CALCULATED = [
  'CONFIDENCE',
  'LOGINV',
  'LOGNORMDIST',
  'NORMDIST',
  'NORMINV',
  'NORMSDIST',
  'NORMSINV',
  'ZTEST',
];

/** The extension names with no subclause, which this family does not calculate. */
const GAPS: readonly (readonly [string, string])[] = [
  ['CONFIDENCE.NORM', '0.05,2,4'],
  ['GAUSS', '1'],
  ['LOGNORM.DIST', '1,0,1,TRUE'],
  ['LOGNORM.INV', '0.5,0,1'],
  ['NORM.DIST', '3,3,2,TRUE'],
  ['NORM.INV', '0.5,3,2'],
  ['NORM.S.DIST', '0,TRUE'],
  ['NORM.S.INV', '0.5'],
  ['PHI', '0'],
  ['Z.TEST', '{1,2,3},2'],
];

describe('the entries', () => {
  test('hold each calculated name once, and no name of the engine', () => {
    const map = entries();
    expect([...map.keys()].sort()).toEqual(CALCULATED);
    for (const name of map.keys()) expect([name, FUNCTIONS.has(name)]).toEqual([name, false]);
  });

  test('keep the argument counts of each subclause', () => {
    const map = entries();
    const bounds = Object.fromEntries([...map].map(([name, e]) => [name, [e.min, e.max]]));
    expect(bounds).toEqual({
      CONFIDENCE: [3, 3],
      LOGINV: [3, 3],
      LOGNORMDIST: [3, 3],
      NORMDIST: [4, 4],
      NORMINV: [3, 3],
      NORMSDIST: [1, 1],
      NORMSINV: [1, 1],
      ZTEST: [2, 3],
    });
    expect(value('NORMDIST(1,0,1)')).toBe('function-not-calculated NORMDIST');
    expect(value('NORMSDIST()')).toBe('function-not-calculated NORMSDIST');
    expect(value('NORMSDIST(1,2)')).toBe('function-not-calculated NORMSDIST');
    expect(value('ZTEST({1})')).toBe('function-not-calculated ZTEST');
    expect(value('ZTEST({1},1,1,1)')).toBe('function-not-calculated ZTEST');
  });

  test('take an empty argument only for the sigma of ZTEST', () => {
    expect(value('NORMINV(0.5,3,)')).toBe('function-not-calculated NORMINV');
    expect(value('NORMDIST(3,3,2,)')).toBe('function-not-calculated NORMDIST');
    expect(value('ZTEST({1,2},,1)')).toBe('function-not-calculated ZTEST');
    expect(value('ZTEST({1,2,3},2,)')).toBe('#NUM!');
  });

  test('leave the extension names uncalculated, in each stored spelling', () => {
    for (const [name, args] of GAPS) {
      expect(value(`${name}(${args})`)).toBe(`function-not-calculated ${name}`);
      expect(value(`_xlfn.${name}(${args})`).startsWith('function-not-calculated')).toBe(true);
    }
  });

  test('a name in another case is the same call', () => {
    expect(value('normsdist(0)')).toBe('0.5');
    expect(value('NormInv(0.5,3,2)')).toBe('3');
  });
});

describe('composition', () => {
  test('family calls take each other and the operators as arguments', () => {
    near('NORMINV(NORMDIST(1.5,0,1,TRUE),0,1)', 1.5, 1e-14);
    near('LOGINV(LOGNORMDIST(4,3.5,1.2),3.5,1.2)', 4, 1e-13);
    near('CONFIDENCE(0.05,2,4)/2', 0.979981992270027, 2e-14);
    expect(value('IF(NORMSDIST(0)=0.5,ZTEST({1,2,3},2),1/0)')).toBe('0.5');
    expect(value('IFERROR(NORMSINV(0),-1)')).toBe('-1');
    expect(value('SUM(NORMSDIST(0),NORMSDIST(0))')).toBe('1');
  });

  test('the step cap stops the whole formula inside any nesting', () => {
    const f = 'NORMSDIST(NORMSINV(0.001))+NORMINV(0.002,0,1)+CONFIDENCE(0.003,1,1)';
    const limited = evalNormal(f, { limits: { maxRunSteps: 500 } });
    expect(limited.value).toBe('limit');
    expect(limited.steps).toBeLessThanOrEqual(500);
    expect(evalNormal(f).value).not.toBe('limit');
  });
});
