/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rearrange family as a whole: its entries, the argument kinds, no array where one value is
// expected, and the arrays through SUM, INDEX and MATCH of the first set and through each other.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { across, array, evalR } from './rearrange-eval';

const NAMES = [
  'CHOOSECOLS',
  'CHOOSEROWS',
  'DROP',
  'EXPAND',
  'HSTACK',
  'MUNIT',
  'SEQUENCE',
  'TAKE',
  'TOCOL',
  'TOROW',
  'VSTACK',
  'WRAPCOLS',
  'WRAPROWS',
];

/** A1:C3 = 1 to 9, row by row. */
const GRID = { ...across(1, [1, 2, 3]), ...across(2, [4, 5, 6]), ...across(3, [7, 8, 9]) };

describe('the rearrange family', () => {
  test('the entries, their counts, and the kinds of their parameters', () => {
    const map = entries();
    expect([...map.keys()]).toEqual(NAMES);
    const shape = Object.fromEntries(
      [...map].map(([name, e]) => [name, [e.min, e.max, e.empty, e.kind(0), e.kind(1)]])
    );
    expect(shape).toEqual({
      CHOOSECOLS: [2, 255, undefined, 'many', 'one'],
      CHOOSEROWS: [2, 255, undefined, 'many', 'one'],
      DROP: [2, 3, 1, 'many', 'one'],
      EXPAND: [2, 4, 1, 'many', 'one'],
      HSTACK: [1, 254, undefined, 'many', 'many'],
      MUNIT: [1, 1, undefined, 'one', 'one'],
      SEQUENCE: [1, 4, 0, 'one', 'one'],
      TAKE: [2, 3, 1, 'many', 'one'],
      TOCOL: [1, 3, 1, 'many', 'one'],
      TOROW: [1, 3, 1, 'many', 'one'],
      VSTACK: [1, 254, undefined, 'many', 'many'],
      WRAPCOLS: [2, 3, 2, 'many', 'one'],
      WRAPROWS: [2, 3, 2, 'many', 'one'],
    });
    // A new map on each call: no caller can change another caller's map.
    expect(entries()).not.toBe(map);
  });

  test('where one value is expected, each call is refused and reads nothing', () => {
    const calls = [
      'CHOOSECOLS(A1:C3,1)',
      'CHOOSEROWS(A1:C3,1)',
      'DROP(A1:C3,1)',
      'EXPAND(A1,2,2,0)',
      'HSTACK(A1,B1)',
      'MUNIT(2)',
      'SEQUENCE(2)',
      'TAKE(A1:C3,1)',
      'TOCOL(A1:C3)',
      'TOROW(A1:C3)',
      'VSTACK(A1,A2)',
      'WRAPCOLS(A1:C1,1)',
      'WRAPROWS(A1:C1,1)',
    ];
    for (const call of calls) {
      const name = call.slice(0, call.indexOf('('));
      for (const text of [call, `ABS(${call})`, `${call}+1`, `IF(TRUE,${call})`])
        expect([text, evalR(text, GRID)]).toEqual([
          text,
          {
            value: `function-not-calculated ${name}`,
            steps: expect.any(Number),
            events: [],
            reads: [],
          },
        ]);
    }
    // A one-item result is refused too: no single-cell formula takes an array value.
    expect(evalR('TAKE(A1:C3,1,1)', GRID).value).toBe('function-not-calculated TAKE');
  });

  test('arrays reach SUM, INDEX and MATCH, and each other', () => {
    expect(evalR('SUM(TAKE(A1:C3,2))', GRID).value).toBe('21');
    expect(evalR('INDEX(CHOOSECOLS(A1:C3,3,1),2,2)', GRID).value).toBe('4');
    expect(evalR('MATCH(8,TOCOL(A1:C3),0)', GRID).value).toBe('8');
    expect(evalR('SUM(SEQUENCE(10))').value).toBe('55');
    expect(evalR('INDEX(VSTACK(A1:C1,SEQUENCE(1,3,10)),2,3)', GRID).value).toBe('12');
    expect(evalR('SUM(IF(TRUE,HSTACK(1,2)))').value).toBe('3');
    expect(array('WRAPROWS(TOCOL(A1:C3),3)', GRID)).toBe('{1,2,3;4,5,6;7,8,9}');
    expect(array('CHOOSEROWS(EXPAND(A1:B2,3,2,0),3,1)', GRID)).toBe('{0,0;1,2}');
    expect(array('DROP(TAKE(SEQUENCE(4,4),3,3),1,1)')).toBe('{6,7;10,11}');
    // An array where the next call takes one value is an array operation (design D4).
    expect(evalR('SUM(ABS(SEQUENCE(2)))').value).toBe('outside-subset array-operation');
  });
});
