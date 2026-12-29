/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// COMBINA and PERCENTOF of the additional math family. COMBINA(n, k) is C(n + k - 1, k), and
// PERCENTOF is the sum of its first argument divided by the sum of its second, each added as SUM
// adds. Each expected value is worked out apart from the engine, with exact integers for COMBINA.
import { describe, expect, test } from 'bun:test';
import { check, PROBES, refused, run, value } from './eval';

describe('additional math family: COMBINA', () => {
  test('exact values', () => {
    check([
      ['COMBINA(4,3)', 20],
      ['COMBINA(10,3)', 220],
      ['COMBINA(3,2)', 6],
      ['COMBINA(1,0)', 1],
      ['COMBINA(1,5)', 1],
      ['COMBINA(5,0)', 1],
      ['COMBINA(5,1)', 5],
      ['COMBINA(2,1000000)', 1000001],
      ['COMBINA(30,30)', 59132290782430712],
      ['COMBINA(9007199254740991,1)', 9007199254740991],
      ['COMBINA(2,9007199254740990)', 9007199254740991],
      ['COMBINA(9007199254740992,0)', 1],
      ['COMBINA(Z3,Z3)', 3],
    ]);
  });

  test('the double range: C(1029,515) is finite, C(1031,516) is #NUM!', () => {
    check([
      ['COMBINA(515,515)', 1.4298206864989e308, 14],
      ['COMBINA(516,516)', '#NUM!'],
      ['COMBINA(1000,1000)', '#NUM!'],
      ['COMBINA(1E+15,1E+15)', '#NUM!'],
    ]);
  });

  test('a fraction, n below 1, k below 0 and n + k - 1 at or past 2^53 are refused', () => {
    check([
      ['COMBINA(4.5,2)', refused('COMBINA')],
      ['COMBINA(4,2.5)', refused('COMBINA')],
      ['COMBINA(0,0)', refused('COMBINA')],
      ['COMBINA(0,1)', refused('COMBINA')],
      ['COMBINA(-1,2)', refused('COMBINA')],
      ['COMBINA(4,-1)', refused('COMBINA')],
      ['COMBINA(Z1,1)', refused('COMBINA')],
      // 9007199254740991 + 2 - 1 is 2^53: a double sum would round it below.
      ['COMBINA(9007199254740991,2)', refused('COMBINA')],
      ['COMBINA(9007199254740994,0)', refused('COMBINA')],
      ['COMBINA(1E+300,1)', refused('COMBINA')],
      ['COMBINA(4)', refused('COMBINA')],
      ['COMBINA(4,2,1)', refused('COMBINA')],
      ['COMBINA(4,)', refused('COMBINA')],
      ['COMBINA(Z4,1)', '#VALUE!'],
      ['COMBINA(Z5,1/0)', '#N/A'],
      ['COMBINA(1/0,Z5)', '#DIV/0!'],
    ]);
  });

  test('work: one step a factor, at most 1025 factors whatever n and k are', () => {
    // Three nodes and min(k, n - 1) = 3 factors.
    expect(run('COMBINA(4,3)').steps).toBe(3 + 3);
    expect(run('COMBINA(2,9007199254740990)').steps).toBe(3 + 1);
    expect(run('COMBINA(1E+15,1E+15)').steps).toBeLessThanOrEqual(3 + 1025);
    expect(run('COMBINA(4503599627370496,4503599627370496)').steps).toBeLessThanOrEqual(3 + 1025);
    expect(run('COMBINA(516,516)', { limits: { maxRunSteps: 100 } }).value).toBe('limit');
  });
});

describe('additional math family: PERCENTOF', () => {
  test('the sum of the subset over the sum of the total', () => {
    check([
      ['PERCENTOF(A1,A1:A5)', 0.04],
      ['PERCENTOF(A1:A2,A1:A5)', 0.16],
      ['PERCENTOF(5,20)', 0.25],
      ['PERCENTOF(-1,4)', -0.25],
      ['PERCENTOF(A1:A5,A1:A5)', 1],
      ['PERCENTOF({1,2},{1,2,3,4})', 0.3],
      // C2 has no cell: the empty value is skipped.
      ['PERCENTOF(C1:C3,C1:C3)', 1],
      ['PERCENTOF(C1,C1:C3)', 0.25],
      ['PERCENTOF(Z1,A1:A5)', 0],
      // IFERROR(Z1,0) gives the empty value of Z1 in the list: it is skipped, as 0 adds nothing.
      ['PERCENTOF(IFERROR(Z1,0),A1:A5)', 0],
      ['PERCENTOF(A1,IFERROR(Z1,0))', refused('PERCENTOF')],
      ['PERCENTOF(A1:A5,A:A)', 1],
      ['PERCENTOF(1E+308,1E+308)', 1],
    ]);
  });

  test('logical values and text, in the list or inside, are refused', () => {
    check([
      ['PERCENTOF(TRUE,1)', refused('PERCENTOF')],
      ['PERCENTOF(1,TRUE)', refused('PERCENTOF')],
      ['PERCENTOF("1",2)', refused('PERCENTOF')],
      ['PERCENTOF(B1,2)', refused('PERCENTOF')],
      ['PERCENTOF(B4,1)', refused('PERCENTOF')],
      ['PERCENTOF(Z2,1)', refused('PERCENTOF')],
      ['PERCENTOF(Z3,1)', refused('PERCENTOF')],
      ['PERCENTOF({1,"a"},1)', refused('PERCENTOF')],
      ['PERCENTOF({1,TRUE},1)', refused('PERCENTOF')],
    ]);
  });

  test('a zero total, a sum past the double range and a ratio past it are refused', () => {
    const big = { ...PROBES, D1: 1e308, D2: 1e308 };
    check([
      ['PERCENTOF(1,0)', refused('PERCENTOF')],
      ['PERCENTOF(A1:A5,Z1)', refused('PERCENTOF')],
      ['PERCENTOF(0,0)', refused('PERCENTOF')],
      ['PERCENTOF(1,{1,-1})', refused('PERCENTOF')],
    ]);
    // An infinite total would make the ratio 0.
    for (const text of ['1,D1:D2', 'D1:D2,D1:D2', 'D1:D2,1', 'D1,1E-10'])
      expect(run(`PERCENTOF(${text})`, { cells: big }).value).toBe(refused('PERCENTOF'));
    // The sum of the total is 0 after its additions round, as for SUM.
    expect(value('PERCENTOF(1,{1E+20,1,-1E+20})')).toBe(refused('PERCENTOF'));
    // Each sum is finite, so the ratio is too.
    expect(run('PERCENTOF(D1,D2)', { cells: big }).result).toEqual({ kind: 'number', value: 1 });
  });

  test('errors stop in order, and no later argument is evaluated', () => {
    check([
      ['PERCENTOF(Z5,1)', '#N/A'],
      ['PERCENTOF(1,Z5)', '#N/A'],
      ['PERCENTOF(B5,Z5)', '#DIV/0!'],
      ['PERCENTOF(A1:B5,1)', refused('PERCENTOF')],
      ['PERCENTOF({1,#N/A},1)', '#N/A'],
      ['PERCENTOF(Z5,COT(0))', '#N/A'],
      ['PERCENTOF(COT(0),Z5)', refused('COT')],
      ['PERCENTOF(1/0,1)', '#DIV/0!'],
    ]);
    // The second argument is not read after the first stops.
    expect(run('PERCENTOF(Z5,A1:A5)').steps).toBe(run('PERCENTOF(Z5,1)').steps);
  });

  test('argument counts other than 2 and empty arguments are refused', () => {
    expect(value('PERCENTOF(A1:A5)')).toBe(refused('PERCENTOF'));
    expect(value('PERCENTOF(1,2,3)')).toBe(refused('PERCENTOF'));
    expect(value('PERCENTOF(1,)')).toBe(refused('PERCENTOF'));
  });

  test('a reference reads its existing cells only, one step each', () => {
    const whole = run('PERCENTOF(A1:A5,A:A)').steps;
    const range = run('PERCENTOF(A1:A5,A1:A5)').steps;
    expect(whole).toBe(range);
    expect(run('PERCENTOF(A1:A5,A1:A5)', { limits: { maxRunSteps: 8 } }).value).toBe('limit');
  });
});
