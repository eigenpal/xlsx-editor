/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The order statistics family (server-workbook-calculation task 4.2) through the `functions` of
// an evaluation. Each expected value is a literal from the subclause of ECMA-376 Part 1, 18.17.7
// (its rule or its example), or the double of the plain arithmetic that the rule gives. The grid
// is in `eval.ts`; each formula is at S!H2, so a range of rows 1 to 3 meets row 2.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { Sample, sortCost } from '../values';
import { run, value } from './eval';

const NAMES = [
  'AVERAGEA',
  'COUNTBLANK',
  'LARGE',
  'MAXA',
  'MEDIAN',
  'MINA',
  'MODE',
  'PERCENTILE',
  'PERCENTRANK',
  'QUARTILE',
  'RANK',
  'SMALL',
];

const NOT = (name: string) => `function-not-calculated ${name}`;
const ARRAY = 'outside-subset array-operation';

/** Each formula and its value as text. */
function expectAll(cases: readonly (readonly [string, string])[]) {
  for (const [formula, want] of cases) expect([formula, value(formula)]).toEqual([formula, want]);
}

describe('the family table', () => {
  test('it holds the twelve standard names, none of the default table, and no extension form', () => {
    const table = entries();
    expect([...table.keys()].sort()).toEqual(NAMES);
    for (const name of NAMES) expect(FUNCTIONS.has(name)).toBe(false);
    for (const name of ['MODE.SNGL', 'PERCENTILE.INC', 'RANK.EQ', 'QUARTILE.EXC'])
      expect(table.has(name)).toBe(false);
  });

  test('control: without the family, each name is not calculated', () => {
    for (const name of NAMES)
      expect(run(`${name}(A1:A5,1)`, { functions: null }).value).toBe(NOT(name));
  });

  test('an extension form stays not calculated with the family', () => {
    expect(value('_xlfn.PERCENTILE.INC({1,2,3},0.5)')).toBe(NOT('PERCENTILE.INC'));
    expect(value('_xlfn.MODE.SNGL({1,2,2})')).toBe(NOT('MODE.SNGL'));
  });
});

describe('AVERAGEA (18.17.7.19)', () => {
  test('logical values and text count; empty cells do not', () => {
    expectAll([
      ['AVERAGEA(1,3)', '2'],
      ['AVERAGEA(Z1,3)', '3'],
      ['AVERAGEA(Z2,3)', '2'],
      // Text in a reference evaluates to 0.
      ['AVERAGEA(Z3,3)', '1.5'],
      ['AVERAGEA(Z4,3)', '1.5'],
      ['AVERAGEA(Y1:Y3,3)', '2.25'],
      ['AVERAGEA(A1:A5)', '5'],
      ['AVERAGEA(Z1:Z4,1,3)', '1'],
      ['AVERAGEA(Z2:Z4)', '0.3333333333333333'],
      ['AVERAGEA(1,3,TRUE)', '1.6666666666666667'],
      // The text of a number written in the list counts as its number.
      ['AVERAGEA(1,3,"5")', '3'],
      ['AVERAGEA({1,3})', '2'],
      ['AVERAGEA({"a",TRUE,4})', '1.6666666666666667'],
      // The examples, with P1 empty, P2 TRUE and P3 FALSE.
      ['AVERAGEA(10,P1)', '10'],
      ['AVERAGEA(10,P2)', '5.5'],
      ['AVERAGEA(10,P3)', '5'],
    ]);
  });

  test('errors, no value, and a text of letters in the list', () => {
    expectAll([
      ['AVERAGEA(Z5,3)', '#N/A'],
      ['AVERAGEA(1,Z5)', '#N/A'],
      ['AVERAGEA(Z1)', '#DIV/0!'],
      ['AVERAGEA("x")', '#VALUE!'],
      ['AVERAGEA(1E308,1E308)', '1e+308'],
    ]);
  });
});

describe('MAXA (18.17.7.206) and MINA (18.17.7.213)', () => {
  test('the examples and the probes', () => {
    expectAll([
      ['MAXA(1,3)', '3'],
      ['MAXA(Z1,3)', '3'],
      ['MAXA(Z2,3)', '3'],
      ['MAXA(Z3,3)', '3'],
      ['MAXA(Z4,3)', '3'],
      ['MAXA(10.4,-3.5,12.6)', '12.6'],
      ['MAXA(10.4,{-3.5,12.6})', '12.6'],
      ['MAXA({"ABC",TRUE})', '0'],
      ['MAXA(-10,-12,-15,B3)', '0'],
      ['MAXA(1,3,"5")', '5'],
      // TRUE and the text "2" count in a reference; "x" does not.
      ['MAXA(Z2:Z4)', '2'],
      ['MAXA(Z1)', '0'],
      ['MINA(1,3)', '1'],
      ['MINA(Z1,3)', '3'],
      ['MINA(Z2,3)', '1'],
      ['MINA(Z3,3)', '2'],
      ['MINA(Z4,3)', '3'],
      ['MINA(10.4,-3.5,12.6)', '-3.5'],
      ['MINA(10.4,{-3.5,12.6})', '-3.5'],
      ['MINA({"ABC",TRUE})', '0'],
      ['MINA(10,12,15,B3)', '0'],
      ['MINA(Z1:Z4,1,3)', '1'],
      ['MINA(1,3,"5")', '1'],
      ['MINA(Z2:Z4)', '1'],
    ]);
  });

  test('errors stop, and a text whose reading depends on the locale is not calculated', () => {
    expectAll([
      ['MAXA(Z5,3)', '#N/A'],
      ['MINA(1,Z5)', '#N/A'],
      ['MAXA("x")', '#VALUE!'],
      ['MINA(C1)', 'text-conversion'],
    ]);
  });
});

describe('MEDIAN (18.17.7.209)', () => {
  test('the examples, the probes and an even count', () => {
    expectAll([
      ['MEDIAN(1,3)', '2'],
      ['MEDIAN(Z1,3)', '3'],
      // A logical value or text in a reference is ignored.
      ['MEDIAN(Z2,3)', '3'],
      ['MEDIAN(Z3,3)', '3'],
      ['MEDIAN(Z4,3)', '3'],
      ['MEDIAN(Y1:Y3,3)', '2.5'],
      ['MEDIAN(1,Y1:Y3)', '1.5'],
      ['MEDIAN(10,20)', '15'],
      ['MEDIAN(-3.5,1.4,6.9,-4.5)', '-1.05'],
      ['MEDIAN({-3.5,1.4,6.9},-4.5)', '-1.05'],
      ['MEDIAN(A1:A5)', '5'],
      ['MEDIAN(Z1:Z4,1,3)', '2'],
      ['MEDIAN(1,3,TRUE)', '1'],
      ['MEDIAN(1,3,"5")', '3'],
      ['MEDIAN({1,3,5,7})', '4'],
      ['MEDIAN({3,1,2})', '2'],
      ['MEDIAN(1E308,1E308)', '1e+308'],
    ]);
  });

  test('an error stops, and no number is not calculated', () => {
    expectAll([
      ['MEDIAN(Z5,3)', '#N/A'],
      ['MEDIAN(Z1)', NOT('MEDIAN')],
      ['MEDIAN(Z2:Z4)', NOT('MEDIAN')],
    ]);
  });
});

describe('MODE (18.17.7.219)', () => {
  test('the first of the most frequent values, and #N/A with no repeat', () => {
    expectAll([
      ['MODE(9,1,5,1,9,5,6,6)', '9'],
      ['MODE(1,9,5,1,9,5,6,6)', '1'],
      ['MODE(5,1,9,5,1,9,6,6)', '5'],
      ['MODE(2,1,1,2)', '2'],
      ['MODE(1,2,2,1)', '1'],
      ['MODE({1,2,2,3})', '2'],
      ['MODE(Y1:Y3,3)', '3'],
      ['MODE(1,Y1:Y3)', '1'],
      ['MODE(1,3,TRUE)', '1'],
      ['MODE(1,3)', '#N/A'],
      ['MODE({1,2,3})', '#N/A'],
      ['MODE(A1:A5)', '#N/A'],
      // A logical value or text in a reference is ignored.
      ['MODE(1,Z2)', '#N/A'],
      ['MODE(Z1:Z4,1,3)', '#N/A'],
      ['MODE(Z1)', '#N/A'],
    ]);
  });

  test('text in the list is #VALUE!, and an error stops', () => {
    expectAll([
      ['MODE(1,3,"5")', '#VALUE!'],
      ['MODE(1,"1")', '#VALUE!'],
      ['MODE(Z5,3)', '#N/A'],
      ['MODE(1,1,Z5)', '#N/A'],
    ]);
  });
});

describe('COUNTBLANK (18.17.7.54)', () => {
  test('empty positions and a formula that gives "" count; a 0 does not', () => {
    expectAll([
      ['COUNTBLANK(Z1:Z4)', '1'],
      ['COUNTBLANK(A1:A5)', '0'],
      ['COUNTBLANK(D1:D3)', '3'],
      ['COUNTBLANK(E1:E2)', '1'],
      ['COUNTBLANK(Z4:Z5)', '0'],
      ['COUNTBLANK(A:A)', '1048571'],
    ]);
  });

  test('an array, a value and several areas are not calculated', () => {
    expectAll([
      ['COUNTBLANK({1,2})', NOT('COUNTBLANK')],
      ['COUNTBLANK(1)', NOT('COUNTBLANK')],
      ['COUNTBLANK((A1,A2))', NOT('COUNTBLANK')],
    ]);
  });

  test('the work is in the existing cells, not in the size of the area', () => {
    expect(run('COUNTBLANK(A:A)').steps).toBe(run('COUNTBLANK(A1:A5)').steps);
  });
});

describe('LARGE (18.17.7.189) and SMALL (18.17.7.295)', () => {
  test('the examples, the probes and the positions', () => {
    expectAll([
      ['LARGE({1,3,5},1)', '5'],
      ['LARGE({3,5,3,5,4;4,2,4,6,7},3)', '5'],
      ['LARGE({3,5,3,5,4;4,2,4,6,7},7)', '4'],
      ['LARGE(A1:A5,2)', '7'],
      ['LARGE({1,3,5},Z2)', '5'],
      ['LARGE({1,3,5},"2")', '3'],
      ['LARGE({1,3,5},{2})', '3'],
      ['LARGE(5,1)', '5'],
      // A fraction takes the next position up.
      ['LARGE({1,3,5},1.9)', '3'],
      ['SMALL({1,3,5},1)', '1'],
      ['SMALL({3,5,3,5,4;4,2,4,6,7},3)', '3'],
      ['SMALL({3,5,3,5,4;4,2,4,6,7},7)', '5'],
      ['SMALL(A1:A5,2)', '3'],
      ['SMALL({1,3,5},Z2)', '1'],
      ['SMALL({1,3,5},1.1)', '3'],
    ]);
  });

  test('positions outside the data, cells that hold no number, and errors', () => {
    expectAll([
      ['LARGE({1,3,5},0)', '#NUM!'],
      ['LARGE({1,3,5},4)', '#NUM!'],
      ['LARGE({1,3,5},-1)', '#NUM!'],
      ['SMALL({1,3,5},0)', '#NUM!'],
      ['SMALL({1,3,5},3.5)', '#NUM!'],
      ['LARGE({1,3,5},Z1)', '#VALUE!'],
      ['LARGE({1,3,5},Z3)', '#VALUE!'],
      ['LARGE({1,3,5},Z4)', '#VALUE!'],
      ['SMALL({1,3,5},Z4)', '#VALUE!'],
      ['LARGE({1,3,5},Z5)', '#N/A'],
      ['LARGE({1,#N/A},1)', '#N/A'],
      ['LARGE(J1:J3,1)', '#DIV/0!'],
    ]);
  });

  test('a calculated position on a boundary is not calculated', () => {
    // 0.07*100 is 7.000000000000001, and 7 at 15 significant digits. The next position is 8 or 7.
    const data = '{9,8,7,6,5,4,3,2,1}';
    expect(value(`LARGE(${data},0.07*100)`)).toBe(NOT('LARGE'));
    expect(value(`SMALL(${data},0.07*100)`)).toBe(NOT('SMALL'));
    // 0.57*100 is just below 57: both readings take one position. 9.000000000000002 is not 9.
    expect(value(`LARGE(${data},0.57*10)`)).toBe('4');
    expect(value(`LARGE(${data},9.000000000000002)`)).toBe(NOT('LARGE'));
    expect(value(`LARGE(${data},6.999999999999999)`)).toBe('3');
  });

  test('several positions, an empty data set and a written value are not calculated', () => {
    expectAll([
      ['LARGE({1,3,5},Y1:Y3)', ARRAY],
      ['SMALL({1,3,5},{1,2})', ARRAY],
      ['SUM(LARGE(A1:A5,{1,2}))', ARRAY],
      ['LARGE(Z1:Z4,1)', NOT('LARGE')],
      ['SMALL("a",1)', NOT('SMALL')],
    ]);
  });

  test('a result inside another function', () => {
    expect(value('SUM(LARGE(A1:A5,1),SMALL(A1:A5,1))')).toBe('10');
  });
});

describe('PERCENTILE (18.17.7.248) and QUARTILE (18.17.7.264)', () => {
  test('the examples, the probes and the interpolation', () => {
    expectAll([
      ['PERCENTILE({1,2,3,4,5},0.25)', '2'],
      ['PERCENTILE({1,3,2,4},0.3)', '1.9'],
      ['PERCENTILE({1,3,2,4},0.75)', '3.25'],
      ['PERCENTILE({1,2,3,4,5},0.5)', '3'],
      ['PERCENTILE({1,2,3,4,5},Z1)', '1'],
      ['PERCENTILE({1,2,3,4,5},Z2)', '5'],
      ['PERCENTILE({1E308,-1E308},0.5)', '0'],
      ['QUARTILE({1,2,3,4,5},1)', '2'],
      ['QUARTILE({1,2,4,7,8,9,10,12},1)', '3.5'],
      ['QUARTILE({1,2,3,4,5},2)', '3'],
      ['QUARTILE({1,2,3,4,5},Z1)', '1'],
      ['QUARTILE({1,2,3,4,5},Z2)', '2'],
      ['QUARTILE({1,2,3,4,5},Z3)', '3'],
      // A range meets row 2: Y2 = 2.
      ['QUARTILE({1,2,3,4,5},Y1:Y3)', '3'],
      // The category truncates to an integer.
      ['QUARTILE({1,2,3},1.9)', '1.5'],
      ['QUARTILE({1,2,3},4)', '3'],
      ['QUARTILE({1,2,3},4.5)', '#NUM!'],
    ]);
  });

  test('a quartile whose integer part is not definite is not calculated', () => {
    // (1-0.9)*10 is 0.9999999999999998, and 1 at 15 significant digits.
    expect(value('QUARTILE({1;2;3;4},(1-0.9)*10)')).toBe(NOT('QUARTILE'));
    expect(value('QUARTILE({1;2;3;4},4.000000000000001)')).toBe(NOT('QUARTILE'));
    expect(value('QUARTILE({1;2;3;4},4.00001)')).toBe('#NUM!');
    expect(value('QUARTILE({1;2;3;4},1.9)')).toBe('1.75');
  });

  test('values outside the range, errors, and an empty data set', () => {
    expectAll([
      ['PERCENTILE({1,2,3},-0.1)', '#NUM!'],
      ['PERCENTILE({1,2,3},1.1)', '#NUM!'],
      ['PERCENTILE({1,2,3,4,5},Z3)', '#NUM!'],
      ['PERCENTILE({1,2,3,4,5},Y1:Y3)', '#NUM!'],
      ['PERCENTILE({1,2,3,4,5},Z4)', '#VALUE!'],
      ['PERCENTILE({1,2,3,4,5},Z5)', '#N/A'],
      ['QUARTILE({1,2,3},5)', '#NUM!'],
      ['QUARTILE({1,2,3},-0.5)', '#NUM!'],
      ['QUARTILE({1,2,3,4,5},Z4)', '#VALUE!'],
      ['QUARTILE({1,2,3,4,5},Z5)', '#N/A'],
      ['PERCENTILE(Z1:Z4,0.5)', NOT('PERCENTILE')],
      ['QUARTILE(Z1:Z4,1)', NOT('QUARTILE')],
    ]);
  });
});

describe('PERCENTRANK (18.17.7.249)', () => {
  test('the rank, its interpolation and its significance', () => {
    expectAll([
      ['PERCENTRANK({1,2,3,4,5},3,3)', '0.5'],
      ['PERCENTRANK({1,2,3,4,5},3)', '0.5'],
      ['PERCENTRANK({1,2,3,4,5},Z2,3)', '0'],
      ['PERCENTRANK({1,2,3,4,5},Z3,3)', '0.25'],
      ['PERCENTRANK({1,2,3,4,5},Y1:Y3,3)', '0.25'],
      ['PERCENTRANK({1,2,3,4,5},3,Z2)', '0.5'],
      ['PERCENTRANK({1,2,3,4,5},3,Z3)', '0.5'],
      // The examples: 1/15 and 2/15, truncated at three decimal places.
      ['PERCENTRANK({12,6,7,9,3,8},4)', '0.066'],
      ['PERCENTRANK({12,6,7,9,3,8},5)', '0.133'],
      ['PERCENTRANK({1,2,2,3},2)', '0.333'],
      ['PERCENTRANK({1,2,2,3},2.5)', '0.666'],
      ['PERCENTRANK({1,2,2,3},2.5,1)', '0.6'],
      // 0.57 is 0.56999999999999995 in binary; the truncation reads it as 0.57.
      ['PERCENTRANK({0,1},0.57,2)', '0.57'],
    ]);
  });

  test('the largest number has the rank 1 at each significance', () => {
    for (let places = 1; places <= 15; places++)
      expect([places, value(`PERCENTRANK({1,2,3},3,${places})`)]).toEqual([places, '1']);
  });

  test('two far apart numbers interpolate a rank without leaving the double range', () => {
    // The difference of -1E308 and 1E308 is above the double range.
    expectAll([
      ['PERCENTRANK({-1E308,1E308},0)', '0.5'],
      ['PERCENTRANK({-1E308,1E308},5E307)', '0.75'],
      ['PERCENTRANK({-1E308,1E308},-5E307)', '0.25'],
    ]);
  });

  test('an offset of the set and of x keeps the rank', () => {
    expectAll([
      ['PERCENTRANK({0,1},0.3)', '0.3'],
      ['PERCENTRANK({1000,1001},1000.3)', '0.3'],
      ['PERCENTRANK({1000,1001},1000.3,15)', '0.3'],
      ['PERCENTRANK({1000000000,1000000001},1000000000.3,6)', '0.3'],
      // The same distances with negative numbers and across zero.
      ['PERCENTRANK({-1001,-1000},-1000.7)', '0.3'],
      ['PERCENTRANK({-1001,-1000},-1000.7,15)', '0.3'],
      ['PERCENTRANK({-0.2,0.1},-0.11)', '0.3'],
      ['PERCENTRANK({-1,1},-0.4)', '0.3'],
    ]);
  });

  test('an x just below a boundary stays below it', () => {
    expectAll([
      ['PERCENTRANK({0,1},0.2999999999999999)', '0.299'],
      ['PERCENTRANK({0,1},0.2999999999999999,15)', '0.299999999999999'],
      ['PERCENTRANK({0,1},0.3000000000000001)', '0.3'],
      // The doubles next to 1000.3 and to -1000.7.
      ['PERCENTRANK({1000,1001},1000.2999999999998)', '0.299'],
      ['PERCENTRANK({1000,1001},1000.3000000000001)', '0.3'],
      ['PERCENTRANK({-1001,-1000},-1000.7000000000002)', '0.299'],
      ['PERCENTRANK({0,1},0.9999999999999999)', '0.999'],
      ['PERCENTRANK({0,1},0.9999999999999999,15)', '0.999999999999999'],
    ]);
  });

  test('fifteen places truncate the last digit', () => {
    expectAll([
      ['PERCENTRANK({1,2,2,3},2,15)', '0.333333333333333'],
      // 2/3 by interpolation, and by a number of the set.
      ['PERCENTRANK({1,2,2,3},2.5,15)', '0.666666666666666'],
      ['PERCENTRANK({1,2,3,4},3,15)', '0.666666666666666'],
      ['PERCENTRANK({0,1},0.123456789012345,15)', '0.123456789012345'],
    ]);
  });

  test('equal neighbors interpolate from the first of the low ones', () => {
    // Between 1000 (rank 0) and 1001 (rank 2/5): 0.3 * 2/5 = 0.12.
    expectAll([
      ['PERCENTRANK({1000,1001,1000,1002,1001,1002},1000.3,2)', '0.12'],
      ['PERCENTRANK({0,1,0,2,1,2},0.3,2)', '0.12'],
      ['PERCENTRANK({1000,1001,1000,1002,1001,1002},1001,2)', '0.4'],
    ]);
  });

  test('the ends of the double range interpolate exactly', () => {
    expectAll([
      ['PERCENTRANK({-1E308,1.7E308},-1.9E307)', '0.3'],
      ['PERCENTRANK({0,1E-307},3E-308)', '0.3'],
      ['PERCENTRANK({0,1E308},1E-307,15)', '0'],
    ]);
  });

  test('a significance of 1 at 15 significant digits is not below 1', () => {
    expect(value('PERCENTRANK({1,2,3},2,0.9999999999999999)')).toBe(NOT('PERCENTRANK'));
    expect(value('PERCENTRANK({1,2,3},2,0.99)')).toBe('#NUM!');
  });

  test('errors, and modes with no stated rule', () => {
    expectAll([
      ['PERCENTRANK({1,2,3},2,0)', '#NUM!'],
      ['PERCENTRANK({1,2,3,4,5},3,Z1)', '#NUM!'],
      ['PERCENTRANK({1,2,3},10)', '#VALUE!'],
      ['PERCENTRANK({1,2,3,4,5},Z1,3)', '#VALUE!'],
      ['PERCENTRANK({1,2,3,4,5},Z4,3)', '#VALUE!'],
      ['PERCENTRANK({1,2,3,4,5},3,Z4)', '#VALUE!'],
      ['PERCENTRANK({1,2,3,4,5},Z5,3)', '#N/A'],
      ['PERCENTRANK({1,2,3,4,5},3,Z5)', '#N/A'],
      ['PERCENTRANK({1,2,3,4,5},3,)', NOT('PERCENTRANK')],
      ['PERCENTRANK({1,2,3},2,1.5)', NOT('PERCENTRANK')],
      ['PERCENTRANK({1,2,3},2,16)', NOT('PERCENTRANK')],
      ['PERCENTRANK({5},5)', NOT('PERCENTRANK')],
    ]);
  });
});

describe('RANK (18.17.7.269)', () => {
  test('the order, the probes and the example', () => {
    expectAll([
      ['RANK(5,A1:A5,0)', '3'],
      ['RANK(5,A1:A5)', '3'],
      ['RANK(5,A1:A5,)', '3'],
      ['RANK(9,A1:A5)', '1'],
      ['RANK(9,A1:A5,1)', '5'],
      ['RANK(Z2,A1:A5,0)', '5'],
      ['RANK(5,A1:A5,Z1)', '3'],
      ['RANK(5,A1:A5,Z2)', '3'],
      ['RANK(5,A1:A5,Z3)', '3'],
      ['RANK(5,A1:A5,Y1:Y3)', '3'],
      // The example: K1:O1 hold 7, 3.5, 3.5, 1 and 2.
      ['RANK(3.5,K1:O1,1)', '3'],
      ['RANK(7,K1:O1,1)', '5'],
      ['RANK(3.5,K1:O1)', '2'],
      // An error in the list is a value that is not numeric: it is ignored.
      ['RANK(1,J1:J3)', '2'],
    ]);
  });

  test('a number that is not in the list, errors, and a list that is no reference', () => {
    expectAll([
      ['RANK(4,A1:A5)', '#N/A'],
      ['RANK(Z1,A1:A5,0)', '#N/A'],
      ['RANK(Z3,A1:A5,0)', '#N/A'],
      ['RANK(Y1:Y3,A1:A5,0)', '#N/A'],
      ['RANK(Z4,A1:A5,0)', '#VALUE!'],
      ['RANK(5,A1:A5,Z4)', '#VALUE!'],
      ['RANK(Z5,A1:A5,0)', '#N/A'],
      ['RANK(5,A1:A5,Z5)', '#N/A'],
      ['RANK(5,{1,3,5})', NOT('RANK')],
      ['RANK(5,5)', NOT('RANK')],
    ]);
  });
});

describe('work', () => {
  test('the sample counts each kept number and each comparison of a sort', () => {
    const counter = new RunCounter(resolveEngineLimits());
    const sample = new Sample(counter);
    for (const n of [5, 1, 4, 2, 3]) sample.add(n);
    expect(counter.steps).toBe(5);
    expect([...sample.sorted()]).toEqual([1, 2, 3, 4, 5]);
    expect(counter.steps).toBe(5 + 15);
    expect([sortCost(0), sortCost(1), sortCost(2), sortCost(5), sortCost(8)]).toEqual([
      0, 0, 2, 15, 24,
    ]);
  });

  test('a sort costs more than the scan of the same numbers', () => {
    const scan = run('AVERAGEA(A1:A5)').steps;
    expect(run('MEDIAN(A1:A5)').steps).toBe(scan + sortCost(5));
    expect(run('LARGE(A1:A5,1)').steps).toBe(run('MEDIAN(A1:A5)').steps + 1);
  });

  test('a run at its step cap calculates, and one step less is a limit', () => {
    for (const formula of [
      'MEDIAN(A1:A5)',
      'MODE(A1:A5,1)',
      'PERCENTRANK(A1:A5,4)',
      'PERCENTRANK(A1:A5,9,15)',
      'PERCENTRANK(A1:A5,1.6,15)',
      'RANK(5,A1:A5)',
    ]) {
      const { steps, value: v } = run(formula);
      expect(v).not.toBe('limit');
      expect(run(formula, { limits: { maxRunSteps: steps } }).value).toBe(v);
      expect(run(formula, { limits: { maxRunSteps: steps - 1 } }).value).toBe('limit');
    }
  });

  test('a scan stops at the first error, before it reads a later argument', () => {
    const stopped = run('MEDIAN(Z5,A1:A5)').steps;
    expect(stopped).toBeLessThan(run('MEDIAN(Z4,A1:A5)').steps);
  });
});
