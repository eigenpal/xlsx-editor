/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The values of the extra ranks family. The cases that ECMA-376 Part 1 gives for MODE
// (Part 1, 18.17.7.219), PERCENTILE (Part 1, 18.17.7.248), PERCENTRANK (Part 1, 18.17.7.249),
// QUARTILE (Part 1, 18.17.7.264) and RANK (Part 1, 18.17.7.269) check the functions that
// follow them. Each other expected value is worked out by hand from the rule in the module
// header.
import { describe, expect, test } from 'bun:test';
import { POSITION_FUNCTIONS } from '../../order-statistics/positions';
import { entries } from '../index';
import { digits15, run, value } from './ranks-eval';

const NAMES = [
  'MODE.MULT',
  'MODE.SNGL',
  'PERCENTILE.EXC',
  'PERCENTILE.INC',
  'PERCENTRANK.EXC',
  'PERCENTRANK.INC',
  'QUARTILE.EXC',
  'QUARTILE.INC',
  'RANK.AVG',
  'RANK.EQ',
];

const notCalculated = (name: string) => `function-not-calculated ${name}`;

describe('extra ranks family', () => {
  test('the map holds exactly the ten extension names', () => {
    expect([...entries().keys()].sort()).toEqual(NAMES);
  });

  test('control: without the family, each name is not calculated', () => {
    const calls: Record<string, string> = {
      'MODE.MULT': 'SUM(MODE.MULT(1,1))',
      'MODE.SNGL': 'MODE.SNGL(1,1)',
      'PERCENTILE.EXC': 'PERCENTILE.EXC(A1:A5,0.5)',
      'PERCENTILE.INC': 'PERCENTILE.INC(A1:A5,0.5)',
      'PERCENTRANK.EXC': 'PERCENTRANK.EXC(A1:A5,3)',
      'PERCENTRANK.INC': 'PERCENTRANK.INC(A1:A5,3)',
      'QUARTILE.EXC': 'QUARTILE.EXC(A1:A5,1)',
      'QUARTILE.INC': 'QUARTILE.INC(A1:A5,1)',
      'RANK.AVG': 'RANK.AVG(3,A1:A5)',
      'RANK.EQ': 'RANK.EQ(3,A1:A5)',
    };
    for (const name of NAMES) {
      const without = run(calls[name]!, { functions: null }).value;
      expect(without).toMatch(/^function-not-/);
      expect(value(calls[name]!)).toMatch(/^[0-9]/);
    }
  });
});

describe('the aliases follow their base functions', () => {
  test('the ECMA-376 examples of the base functions', () => {
    // Part 1, 18.17.7.219, 18.17.7.248, 18.17.7.264 and 18.17.7.269.
    expect(value('MODE.SNGL(9,1,5,1,9,5,6,6)')).toBe('9');
    expect(value('MODE.SNGL(1,9,5,1,9,5,6,6)')).toBe('1');
    expect(value('MODE.SNGL(5,1,9,5,1,9,6,6)')).toBe('5');
    expect(value('PERCENTILE.INC({1,3,2,4},0.3)')).toBe('1.9');
    expect(value('PERCENTILE.INC({1,3,2,4},0.75)')).toBe('3.25');
    expect(value('QUARTILE.INC(B1:B8,1)')).toBe('3.5');
    expect(value('RANK.EQ(L1,K1:O1,1)')).toBe('3');
    expect(value('RANK.EQ(L1,K1:O1)')).toBe('2');
    expect(value('RANK.EQ(K1,K1:O1,1)')).toBe('5');
  });

  test('independent cases: position 2.6 of five numbers, and a tie of three', () => {
    // (5 - 1) * 0.4 + 1 = 2.6: 20 + 0.6 * (35 - 20) = 29.
    expect(value('PERCENTILE.INC({15,20,35,40,50},0.4)')).toBe('29');
    // P1:P6 is 5, 5, 5, 2, 8, 1: one number above 5, two below.
    expect(value('RANK.EQ(5,P1:P6)')).toBe('2');
    expect(value('RANK.EQ(5,P1:P6,1)')).toBe('3');
    expect(value('MODE.SNGL(1,2,3)')).toBe('#N/A');
  });

  test('a refusal of the call names the alias; a nested refusal keeps its own name', () => {
    expect(value('PERCENTILE.INC(Z1,0.5)')).toBe(notCalculated('PERCENTILE.INC'));
    expect(value('RANK.EQ(3.5,{1,2})')).toBe(notCalculated('RANK.EQ'));
    const functions = new Map([...entries(), ...POSITION_FUNCTIONS]);
    const nested = run('PERCENTILE.INC(A1:A5,PERCENTILE(Z1,0.5))', { functions }).value;
    expect(nested).toBe(notCalculated('PERCENTILE'));
  });

  test('an alias counts the same work as its base function', () => {
    const functions = new Map([...entries(), ...POSITION_FUNCTIONS]);
    for (const [alias, base] of [
      ['PERCENTILE.INC(A1:A5,0.3)', 'PERCENTILE(A1:A5,0.3)'],
      ['QUARTILE.INC(B1:B8,3)', 'QUARTILE(B1:B8,3)'],
      ['RANK.EQ(5,P1:P6,1)', 'RANK(5,P1:P6,1)'],
    ] as const) {
      expect(run(alias, { functions })).toEqual(run(base, { functions }));
    }
  });
});

describe('PERCENTILE.EXC and QUARTILE.EXC', () => {
  test('the position (n + 1) * k of the sorted numbers', () => {
    // A1:A5 is 1, 3, 5, 7, 9: position 3, 1.5 and 1.
    expect(value('PERCENTILE.EXC(A1:A5,0.5)')).toBe('5');
    expect(value('PERCENTILE.EXC(A1:A5,0.25)')).toBe('2');
    expect(value('PERCENTILE.EXC(A1:A5,1/6)')).toBe('1');
    // 6 * 0.8 is 4.800000000000001 in binary; the position reads as 4.8: 7 + 0.8 * 2.
    expect(digits15('PERCENTILE.EXC(A1:A5,0.8)')).toBe('8.6');
    // (5 + 1) * 0.4 = 2.4: 20 + 0.4 * (35 - 20) = 26, where the inclusive form gives 29.
    expect(value('PERCENTILE.EXC({15,20,35,40,50},0.4)')).toBe('26');
    // B1:B8 is 1, 2, 4, 7, 8, 9, 10, 12: positions 2.25, 4.5 and 6.75.
    expect(value('QUARTILE.EXC(B1:B8,1)')).toBe('2.5');
    expect(value('QUARTILE.EXC(B1:B8,2)')).toBe('7.5');
    expect(value('QUARTILE.EXC(B1:B8,3)')).toBe('9.75');
    expect(value('QUARTILE.EXC(B1:B8,3.9)')).toBe('9.75');
    expect(value('PERCENTILE.EXC(1,0.5)')).toBe('1');
  });

  test('a position outside 1 to n, and a k outside its range, are #NUM!', () => {
    for (const formula of [
      'PERCENTILE.EXC(A1:A5,0.1)',
      'PERCENTILE.EXC(A1:A5,0.9)',
      'PERCENTILE.EXC(A1:A5,0)',
      'PERCENTILE.EXC(A1:A5,1)',
      'PERCENTILE.EXC(A1:A5,-0.5)',
      'QUARTILE.EXC(B1:B8,0)',
      'QUARTILE.EXC(B1:B8,0.5)',
      'QUARTILE.EXC(B1:B8,4)',
      'QUARTILE.EXC({1,2},1)',
    ]) {
      expect(value(formula)).toBe('#NUM!');
    }
  });

  test('a quart whose integer part is not definite is not calculated', () => {
    // (1-0.9)*10 is 0.9999999999999998, and 1 at 15 significant digits.
    expect(value('QUARTILE.EXC(B1:B8,(1-0.9)*10)')).toBe(notCalculated('QUARTILE.EXC'));
    expect(value('QUARTILE.EXC(B1:B8,1.9)')).toBe(value('QUARTILE.EXC(B1:B8,1)'));
  });

  test('two far apart numbers interpolate without leaving the double range', () => {
    expect(value('PERCENTILE.EXC({-1E308,1E308},0.5)')).toBe('0');
    expect(value('PERCENTILE.EXC({1E308,1.5E308},0.5)')).toBe('1.25e+308');
  });

  test('errors stop, and the data set keeps only numbers from a reference or array', () => {
    expect(value('PERCENTILE.EXC({1,"a",TRUE,3},0.5)')).toBe('2');
    expect(value('PERCENTILE.EXC(D1:D4,0.5)')).toBe('2');
    expect(value('PERCENTILE.EXC({1,#N/A,3},0.5)')).toBe('#N/A');
    expect(value('PERCENTILE.EXC(E1:E3,0.5)')).toBe('#DIV/0!');
    expect(value('PERCENTILE.EXC(A1:A5,#N/A)')).toBe('#N/A');
    expect(value('PERCENTILE.EXC(#N/A,0.5)')).toBe('#N/A');
    expect(value('QUARTILE.EXC(A1:A5,Z4)')).toBe('#VALUE!');
  });

  test('an empty set, written text and an empty k are not calculated', () => {
    expect(value('PERCENTILE.EXC(Z1,0.5)')).toBe(notCalculated('PERCENTILE.EXC'));
    expect(value('QUARTILE.EXC(Z1:Z2,1)')).toBe(notCalculated('QUARTILE.EXC'));
    expect(value('PERCENTILE.EXC("a",0.5)')).toBe(notCalculated('PERCENTILE.EXC'));
    expect(value('PERCENTILE.EXC(A1:A5,)')).toBe(notCalculated('PERCENTILE.EXC'));
  });
});

describe('PERCENTRANK.INC and PERCENTRANK.EXC', () => {
  test('the ECMA-376 examples of PERCENTRANK, truncated at three places', () => {
    // Part 1, 18.17.7.249: 0.0666... gives 0.066, and 0.1333... gives 0.133.
    expect(value('PERCENTRANK.INC(C1:C6,4)')).toBe('0.066');
    expect(value('PERCENTRANK.INC(C1:C6,5)')).toBe('0.133');
  });

  test('inclusive ranks: a number of the set, interpolation and the significance', () => {
    // {1,2,2,3}: one number below 2, over n - 1 = 3.
    expect(value('PERCENTRANK.INC({1,2,2,3},2)')).toBe('0.333');
    // Between 2 (rank 1/3, the first of the two) and 3 (rank 1), halfway: 2/3.
    expect(value('PERCENTRANK.INC({1,2,2,3},2.5)')).toBe('0.666');
    expect(value('PERCENTRANK.INC({1,2,2,3},2.5,1)')).toBe('0.6');
    expect(value('PERCENTRANK.INC({1,2,2,3},1)')).toBe('0');
    expect(value('PERCENTRANK.INC({1,2,2,3},3)')).toBe('1');
    expect(value('PERCENTRANK.INC({1,2,2,3},3,15)')).toBe('1');
    // 0.57 is 0.56999999999999995 in binary; the truncation reads it as 0.57.
    expect(value('PERCENTRANK.INC({0,1},0.57,2)')).toBe('0.57');
    expect(value('PERCENTRANK.INC(D1:D4,1)')).toBe('0');
  });

  test('exclusive ranks: the count below plus 1, over n + 1', () => {
    expect(value('PERCENTRANK.EXC({1,2,3,4,5},3)')).toBe('0.5');
    expect(value('PERCENTRANK.EXC({1,2,3,4,5},1)')).toBe('0.166');
    expect(value('PERCENTRANK.EXC({1,2,3,4,5},5)')).toBe('0.833');
    // Between 2 (2/6) and 3 (3/6), halfway: 2.5/6.
    expect(value('PERCENTRANK.EXC({1,2,3,4,5},2.5)')).toBe('0.416');
    // Between 3 (1/7) and 6 (2/7), a third of the way: 4/21 = 0.190476...
    expect(value('PERCENTRANK.EXC(C1:C6,4)')).toBe('0.19');
    expect(value('PERCENTRANK.EXC(C1:C6,4,5)')).toBe('0.19047');
    // (1 + 0.57) / 3 = 0.52333...
    expect(value('PERCENTRANK.EXC({0,1},0.57)')).toBe('0.523');
    expect(value('PERCENTRANK.EXC({5},5)')).toBe('0.5');
    // (1 + 0.8) / 3 = 0.6, with and without an offset of 1000.
    expect(value('PERCENTRANK.EXC({0,1},0.8)')).toBe('0.6');
    expect(value('PERCENTRANK.EXC({1000,1001},1000.8)')).toBe('0.6');
    expect(value('PERCENTRANK.EXC({1000,1001},1000.7999999999998)')).toBe('0.599');
  });

  test('two far apart numbers interpolate a rank without leaving the double range', () => {
    // 0 is halfway between -1E308 and 1E308, whose difference is above the double range.
    expect(value('PERCENTRANK.INC({-1E308,1E308},0)')).toBe('0.5');
    expect(value('PERCENTRANK.EXC({-1E308,1E308},0)')).toBe('0.5');
  });

  test('a significance below 1 is #NUM!, and other cases without evidence are refused', () => {
    expect(value('PERCENTRANK.INC({1,2,2,3},2.5,0)')).toBe('#NUM!');
    expect(value('PERCENTRANK.EXC({1,2,2,3},2.5,-1)')).toBe('#NUM!');
    for (const [formula, name] of [
      ['PERCENTRANK.INC({1,2,2,3},2.5,1.5)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.INC({1,2,2,3},2.5,16)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.INC({1,2,2,3},2.5,0.9999999999999999)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.INC({1,2,2,3},10)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.INC({1,2,2,3},0)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.INC({5},5)', 'PERCENTRANK.INC'],
      ['PERCENTRANK.EXC({1,2},0.5)', 'PERCENTRANK.EXC'],
      ['PERCENTRANK.EXC(Z1,1)', 'PERCENTRANK.EXC'],
    ] as const) {
      expect(value(formula)).toBe(notCalculated(name));
    }
  });

  test('x converts by design D3, and errors stop', () => {
    expect(value('PERCENTRANK.INC(A1:A5,Z3)')).toBe('0.25');
    expect(value('PERCENTRANK.INC(A1:A5,"3")')).toBe('0.25');
    expect(value('PERCENTRANK.INC(A1:A5,Z4)')).toBe('#VALUE!');
    expect(value('PERCENTRANK.INC(E1:E3,1)')).toBe('#DIV/0!');
    expect(value('PERCENTRANK.EXC(A1:A5,Z5)')).toBe('#N/A');
  });

  test('PERCENTRANK.INC and PERCENTRANK give the same ranks', () => {
    const functions = new Map([...entries(), ...POSITION_FUNCTIONS]);
    for (const args of [
      'C1:C6,4',
      'C1:C6,5',
      'C1:C6,12,15',
      '{1,2,2,3},2.5,1',
      '{1000,1001},1000.3',
      '{0,1},0.9999999999999999,15',
      '{-1E308,1E308},5E307',
    ]) {
      const base = run(`PERCENTRANK(${args})`, { functions });
      expect(base.value).toMatch(/^[0-9]/);
      expect(run(`PERCENTRANK.INC(${args})`, { functions })).toEqual(base);
    }
  });
});

describe('RANK.AVG', () => {
  test('equal numbers share the mean of their ranks', () => {
    // K1:O1 is 7, 3.5, 3.5, 1, 2 (Part 1, 18.17.7.269): ascending ranks 3 and 4, descending 2 and
    // 3.
    expect(value('RANK.AVG(L1,K1:O1,1)')).toBe('3.5');
    expect(value('RANK.AVG(L1,K1:O1)')).toBe('2.5');
    expect(value('RANK.AVG(K1,K1:O1,1)')).toBe('5');
    // P1:P6 is 5, 5, 5, 2, 8, 1: descending ranks 2 to 4, ascending 3 to 5.
    expect(value('RANK.AVG(5,P1:P6)')).toBe('3');
    expect(value('RANK.AVG(5,P1:P6,1)')).toBe('4');
    // Q1:Q6 is 1, 1, 2, 2, 3, 3; an empty order and 0 are descending, -2 ascending.
    expect(value('RANK.AVG(1,Q1:Q6,)')).toBe('5.5');
    expect(value('RANK.AVG(1,Q1:Q6,0)')).toBe('5.5');
    expect(value('RANK.AVG(1,Q1:Q6,-2)')).toBe('1.5');
    expect(value('RANK.AVG(Z3,Q1:Q6)')).toBe('1.5');
  });

  test('errors and text in the list are ignored, and a missing number is #N/A', () => {
    expect(value('RANK.AVG(1,E1:E3)')).toBe('2');
    expect(value('RANK.AVG(3,D1:D4,1)')).toBe('2');
    expect(value('RANK.AVG(9,K1:O1)')).toBe('#N/A');
    expect(value('RANK.AVG(Z5,K1:O1)')).toBe('#N/A');
    expect(value('RANK.AVG(Z4,K1:O1)')).toBe('#VALUE!');
  });

  test('a list that is not a reference is not calculated, as for RANK', () => {
    expect(value('RANK.AVG(3.5,{1,2})')).toBe(notCalculated('RANK.AVG'));
    expect(value('RANK.AVG(1,#N/A)')).toBe(notCalculated('RANK.AVG'));
    expect(value('RANK.AVG(1,1)')).toBe(notCalculated('RANK.AVG'));
  });
});

describe('MODE.MULT', () => {
  test('each most frequent value, to a function that takes several values', () => {
    expect(value('SUM(MODE.MULT(1,2,2,3,3,4))')).toBe('5');
    expect(value('COUNT(MODE.MULT(1,2,2,3,3,4))')).toBe('2');
    expect(value('MAX(MODE.MULT(9,1,9,1,5))')).toBe('9');
    expect(value('MIN(MODE.MULT(9,1,9,1,5))')).toBe('1');
    expect(value('SUM(MODE.MULT(Q1:Q6))')).toBe('6');
    expect(value('SUM(MODE.MULT(D1:D4,1))')).toBe('1');
    expect(value('SUM(MODE.MULT(TRUE,1))')).toBe('1');
    expect(value('SUM(MODE.MULT({1,2,2,"a"}))')).toBe('2');
  });

  test('no repeated value is #N/A, and errors stop', () => {
    expect(value('SUM(MODE.MULT(1,2,3))')).toBe('#N/A');
    expect(value('SUM(MODE.MULT(Z1))')).toBe('#N/A');
    expect(value('SUM(MODE.MULT("a",1,1))')).toBe('#VALUE!');
    expect(value('SUM(MODE.MULT(E1:E3))')).toBe('#DIV/0!');
    expect(value('SUM(MODE.MULT(1,1,Z5))')).toBe('#N/A');
  });

  test('in a cell or an operator, the array has no place and is not calculated', () => {
    expect(value('MODE.MULT(1,2,2)')).toBe(notCalculated('MODE.MULT'));
    expect(value('1+MODE.MULT(1,1)')).toBe(notCalculated('MODE.MULT'));
  });
});
