/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The extra moments family as a whole: its table, a run without it, the default functions beside
// it, the work that each call counts on the run counter, and the inputs that it refuses.
import { describe, expect, test } from 'bun:test';
import { FUNCTIONS } from '../../../functions';
import { entries as regression } from '../../regression/index';
import { entries } from '../index';
import { BOTH, calc, GRID } from './eval';

const NAMES = [
  'COVARIANCE.P',
  'COVARIANCE.S',
  'FORECAST.LINEAR',
  'SKEW.P',
  'STDEV.P',
  'STDEV.S',
  'VAR.P',
  'VAR.S',
];

const NOT = (name: string) => `function-not-calculated ${name}`;

/** One call of each entry over the grid, with a number result. */
const CALLS = [
  'STDEV.S(A1:A5)',
  'STDEV.P(A1:A5)',
  'VAR.S(A1:A5)',
  'VAR.P(A1:A5)',
  'SKEW.P(1,A1:A5,2)',
  'COVARIANCE.P(A1:A5,B1:B5)',
  'COVARIANCE.S(A1:A5,B1:B5)',
  'FORECAST.LINEAR(4,B1:B5,A1:A5)',
];

describe('the family table', () => {
  test('it holds the eight extension spellings, none of another table', () => {
    const table = entries();
    expect([...table.keys()].sort()).toEqual(NAMES);
    const others = regression();
    for (const name of NAMES) {
      expect([name, FUNCTIONS.has(name), others.has(name)]).toEqual([name, false, false]);
    }
    expect(entries()).not.toBe(table);
  });

  test('the argument counts and kinds', () => {
    const table = entries();
    const shape = (name: string) => {
      const e = table.get(name)!;
      return [e.min, e.max, e.kind(0), e.kind(1), e.kind(2)];
    };
    for (const name of ['STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'SKEW.P'])
      expect([name, ...shape(name)]).toEqual([name, 1, Infinity, 'many', 'many', 'many']);
    expect(shape('COVARIANCE.P').slice(0, 4)).toEqual([2, 2, 'many', 'many']);
    expect(shape('COVARIANCE.S').slice(0, 4)).toEqual([2, 2, 'many', 'many']);
    expect(shape('FORECAST.LINEAR')).toEqual([3, 3, 'one', 'many', 'many']);
  });

  test('control: without the family, each name is not calculated', () => {
    for (const call of CALLS) {
      const name = call.slice(0, call.indexOf('('));
      expect(calc(call, GRID, undefined, new Map()).value).toBe(NOT(name));
    }
  });

  test('a saved prefix reaches the same entry', () => {
    expect(calc('_xlfn.STDEV.S(A1:A5)').value).toBe(calc('STDEV.S(A1:A5)').value);
    expect(calc('_xlfn.COVARIANCE.P(A1:A5,B1:B5)').value).toBe('8');
  });

  test('the default functions stay beside the family, and the family nests', () => {
    expect(calc('ROUND(STDEV.S(1,3),3)').value).toBe('1.414');
    expect(calc('SUM(VAR.P(1,3),COVARIANCE.S({1,2},{3,5}))').value).toBe('2');
    expect(calc('IF(VAR.S(1,3)=2,"yes","no")').value).toBe('"yes"');
    expect(calc('VAR.P(STDEV.P(1,3),VAR.P(1,3))').value).toBe('0');
    expect(calc('STDEV.S(A1:A5)=STDEV(A1:A5)', GRID, undefined, BOTH).value).toBe('TRUE');
  });
});

describe('work', () => {
  test('each further number of a reference costs the same exact steps', () => {
    const steps = (text: string) => calc(text).steps;
    // A cell read, then one step for each power above the first.
    expect(steps('VAR.P(A1:A5)') - steps('VAR.P(A1:A4)')).toBe(1 + 1);
    expect(steps('STDEV.S(A1:A5)') - steps('STDEV.S(A1:A4)')).toBe(1 + 1);
    expect(steps('SKEW.P(A1:A5)') - steps('SKEW.P(A1:A4)')).toBe(1 + 2);
    // Two reads, one kept value, one pair, and three products.
    expect(steps('COVARIANCE.P(A1:A5,B1:B5)') - steps('COVARIANCE.P(A1:A4,B1:B4)')).toBe(7);
    expect(steps('FORECAST.LINEAR(4,B1:B5,A1:A5)') - steps('FORECAST.LINEAR(4,B1:B4,A1:A4)')).toBe(
      7
    );
  });

  test('a run at its step cap calculates, and one step less is a limit', () => {
    for (const formula of [
      ...CALLS,
      'STDEV.P(1E200,-1E200)',
      'SKEW.P(1E200,-1E200,1E200)',
      'VAR.S(C1:C3,E1:E3,G1:G3)',
    ]) {
      const { steps, value } = calc(formula);
      expect([formula, value]).not.toEqual([formula, 'limit']);
      expect([formula, calc(formula, GRID, { maxRunSteps: steps }).value]).toEqual([
        formula,
        value,
      ]);
      expect([formula, calc(formula, GRID, { maxRunSteps: steps - 1 }).value]).toEqual([
        formula,
        'limit',
      ]);
    }
  });

  test('a whole column reads its existing cells only', () => {
    expect(calc('VAR.S(A:A)')).toEqual(calc('VAR.S(A1:A5)'));
    expect(calc('SKEW.P(A:A)')).toEqual(calc('SKEW.P(A1:A5)'));
    expect(calc('COVARIANCE.P(A:A,B:B)').value).toBe('8');
    expect(calc('FORECAST.LINEAR(4,B:B,A:A)').value).toBe('5');
    // A whole column is one grid of rows; its read costs the existing cells, not the rows.
    expect(calc('COVARIANCE.P(A:A,B:B)').steps).toBeLessThan(100);
  });

  test('an error stops the call before the later arguments', () => {
    // An error in the list stops a spread; inside a reference, SKEW.P stops on it too.
    const stopped = calc('VAR.S(1/0,A1:A5)');
    expect(stopped.value).toBe('#DIV/0!');
    expect(stopped.steps).toBeLessThan(calc('VAR.S(1/1,A1:A5)').steps);
    expect(calc('SKEW.P(Z5,A1:A5)').value).toBe('#N/A');
    expect(calc('SKEW.P(Z5,A1:A5)').steps).toBeLessThan(calc('SKEW.P(Z4,A1:A5)').steps);
    expect(calc('FORECAST.LINEAR(Z5,A1:A5,B1:B5)').steps).toBeLessThan(
      calc('FORECAST.LINEAR(Z1,A1:A5,B1:B5)').steps
    );
    expect(calc('COVARIANCE.P(F1:F3,A1:A5)').steps).toBeLessThan(
      calc('COVARIANCE.P(A1:A3,A1:A3)').steps
    );
  });
});

describe('refused inputs', () => {
  test('a value that the reader does not know stops each entry', () => {
    const cells = { ...GRID, H1: 'unknown' as const };
    for (const call of [
      'STDEV.S(A1:A5,H1)',
      'SKEW.P(H1,A1:A5)',
      'COVARIANCE.P(A1:A2,H1:H2)',
      'FORECAST.LINEAR(H1,A1:A5,B1:B5)',
    ]) {
      const got = calc(call, cells).value;
      expect([call, got.startsWith('unknown-input ')]).toEqual([call, true]);
    }
  });

  test('an empty argument, or too few arguments, is not calculated', () => {
    // No predefined subclause states a value for an empty argument.
    for (const call of [
      'VAR.S(1,,3)',
      'SKEW.P(1,,4)',
      'STDEV.P()',
      'COVARIANCE.P(,A1:A2)',
      'COVARIANCE.S(A1:A2)',
      'FORECAST.LINEAR(,A1:A2,B1:B2)',
      'FORECAST.LINEAR(1,,A1:A2)',
    ]) {
      const name = call.slice(0, call.indexOf('('));
      expect([call, calc(call).value]).toEqual([call, NOT(name)]);
    }
  });
});
