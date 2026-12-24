/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The statistical regression family as a whole: its table, a run without it, the default
// functions beside it, and the work that each call counts on the run counter.
import { describe, expect, test } from 'bun:test';
import { RunCounter, resolveEngineLimits } from '../../../engine-limits';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { Sample } from '../values';
import { run, value } from './eval';

const NAMES = [
  'AVEDEV',
  'CORREL',
  'COVAR',
  'DEVSQ',
  'FISHER',
  'FISHERINV',
  'FORECAST',
  'FREQUENCY',
  'GEOMEAN',
  'GROWTH',
  'HARMEAN',
  'INTERCEPT',
  'KURT',
  'LINEST',
  'LOGEST',
  'PEARSON',
  'PERMUT',
  'PROB',
  'RSQ',
  'SKEW',
  'SLOPE',
  'STANDARDIZE',
  'STDEV',
  'STDEVA',
  'STDEVP',
  'STDEVPA',
  'STEYX',
  'TREND',
  'TRIMMEAN',
  'VAR',
  'VARA',
  'VARP',
  'VARPA',
];

/** The extension forms of these functions: they are entries of another family, or of none. */
const EXTENSIONS = [
  'COVARIANCE.P',
  'COVARIANCE.S',
  'FORECAST.LINEAR',
  'PERMUTATIONA',
  'SKEW.P',
  'STDEV.P',
  'STDEV.S',
  'VAR.P',
  'VAR.S',
];

const NOT = (name: string) => `function-not-calculated ${name}`;

describe('the family table', () => {
  test('it holds the standard and compatibility names, none of the default table', () => {
    const table = entries();
    expect([...table.keys()].sort()).toEqual(NAMES);
    for (const name of NAMES) expect(FUNCTIONS.has(name)).toBe(false);
    for (const name of EXTENSIONS) expect(table.has(name)).toBe(false);
  });

  test('control: without the family, each name is not calculated', () => {
    for (const name of NAMES)
      expect(run(`${name}(A1:A5,1)`, { functions: null }).value).toBe(NOT(name));
  });

  test('an extension form stays not calculated with the family', () => {
    expect(value('_xlfn.STDEV.S(1,2)')).toBe(NOT('STDEV.S'));
    expect(value('_xlfn.COVARIANCE.P({1,2},{1,2})')).toBe(NOT('COVARIANCE.P'));
    expect(value('_xlfn.FORECAST.LINEAR(1,{1,2},{1,2})')).toBe(NOT('FORECAST.LINEAR'));
  });

  test('the default functions stay beside the family, and an array result stays whole', () => {
    expect(value('SUM(FREQUENCY({1,2,3,4},{2}))')).toBe('4');
    expect(value('SUM(TREND({2,4,6},{1,2,3},{4,5}))')).toBe('18');
    expect(value('ROUND(STDEVP(1,3),0)+VAR(1,3)')).toBe('3');
    expect(value('IF(CORREL({1,2,3},{2,4,6})=1,"yes","no")')).toBe('"yes"');
  });
});

describe('work', () => {
  test('a sample counts one step for each kept number and each pass', () => {
    const counter = new RunCounter(resolveEngineLimits());
    const sample = new Sample(counter);
    for (const n of [1, 2, 3]) sample.add(n);
    expect(counter.steps).toBe(3);
    sample.pass();
    expect(counter.steps).toBe(6);
  });

  test('each further number of a reference costs the same exact steps', () => {
    const more = (name: string, args: (last: number) => string) =>
      run(`${name}(${args(5)})`).steps - run(`${name}(${args(4)})`).steps;
    const one = (last: number) => `A1:A${last}`;
    const two = (last: number) => `A1:A${last},B1:B${last}`;
    // A cell read, then one step for each power above the first. No list and no second pass.
    expect(more('VARP', one)).toBe(1 + 1);
    expect(more('DEVSQ', one)).toBe(1 + 1);
    expect(more('SKEW', one)).toBe(1 + 2);
    expect(more('KURT', one)).toBe(1 + 3);
    // A read, a kept number, and a second pass after the mean or the minimum is known.
    expect(more('AVEDEV', one)).toBe(1 + 1 + 1);
    expect(more('HARMEAN', one)).toBe(1 + 1 + 1);
    expect(more('GEOMEAN', one)).toBe(1 + 1);
    // Two reads, one kept value, one pair, and three products.
    expect(more('CORREL', two)).toBe(2 + 1 + 1 + 3);
    // Two reads, two kept values, and three products.
    expect(more('LINEST', two)).toBe(2 + 2 + 3);
    // A read, a kept value and a search of three bins.
    expect(more('FREQUENCY', (last) => `A1:A${last},{2,4,6}`)).toBe(3);
    // The call, the reference and the area, then two steps for each of five numbers.
    expect(run('VARP(A1:A5)').steps).toBe(3 + 5 * 2);
  });

  test('a whole column reads its existing cells only', () => {
    expect(run('VARP(A:A)')).toEqual(run('VARP(A1:A5)'));
    expect(run('CORREL(A:A,B:B)')).toEqual(run('CORREL(A1:A5,B1:B5)'));
    expect(run('LINEST(A:A)').value).toBe(NOT('LINEST'));
  });

  test('an error stops the call before the later arguments', () => {
    const stopped = run('AVEDEV(Z5,A1:A5)');
    expect(stopped.value).toBe('#N/A');
    expect(stopped.steps).toBeLessThan(run('AVEDEV(Z4,A1:A5)').steps);
    expect(run('FORECAST(Z5,A1:A5,B1:B5)').steps).toBeLessThan(
      run('FORECAST(Z1,A1:A5,B1:B5)').steps
    );
  });

  test('a run at its step cap calculates, and one step less is a limit', () => {
    for (const formula of [
      'VARA(A1:A5,Z4)',
      'KURT(A1:A5)',
      'TRIMMEAN(A1:A5,0.4)',
      'GEOMEAN(1E200,1E200,1E200)',
      'CORREL(A1:A5,B1:B5)',
      'PROB({1,2,3},{0.2,0.3,0.5},2,3)',
      'PERMUT(10,4)',
      'INDEX(LINEST({1,3,2},{1,2,3},TRUE,TRUE),5,2)',
      'INDEX(GROWTH({2,4,8},{1,2,3},{4,5}),2)',
      'INDEX(FREQUENCY(A1:A5,A1:A2),3)',
    ]) {
      const { steps, value: v } = run(formula);
      expect([formula, v]).not.toEqual([formula, 'limit']);
      expect([formula, run(formula, { limits: { maxRunSteps: steps } }).value]).toEqual([
        formula,
        v,
      ]);
      expect([formula, run(formula, { limits: { maxRunSteps: steps - 1 } }).value]).toEqual([
        formula,
        'limit',
      ]);
    }
  });
});
