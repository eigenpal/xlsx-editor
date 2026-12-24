/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Controls of the lookup and reference family: its exact names, the extensions that stay not
// calculated, and the forms of the first set (INDEX 18.17.7.166, MATCH 18.17.7.204, VLOOKUP
// 18.17.7.343) that differ from the subclause text or stay not calculated. The family replaces
// no entry of the first set.
import { describe, expect, test } from 'bun:test';
import { FUNCTIONS } from '../../../functions';
import { entries } from '../index';
import { column, GRID, value } from './reference-eval';

describe('the family', () => {
  test('has the entries of this family only, and replaces no entry of the first set', () => {
    const names = [...entries().keys()];
    expect(names).toEqual([
      'ADDRESS',
      'AREAS',
      'CHOOSE',
      'COLUMN',
      'COLUMNS',
      'LOOKUP',
      'ROW',
      'ROWS',
    ]);
    for (const name of names) expect(FUNCTIONS.has(name)).toBe(false);
  });

  test('each call of entries gives a new map', () => {
    expect(entries()).not.toBe(entries());
  });

  test('the extensions have no evidence here and stay not calculated', () => {
    expect(value('XLOOKUP(1,A1:A2,B1:B2)', GRID)).toBe('function-not-calculated XLOOKUP');
    expect(value('_xlfn.XLOOKUP(1,A1:A2,B1:B2)', GRID)).toBe('function-not-calculated XLOOKUP');
    expect(value('_xlfn.XMATCH(1,A1:A2)', GRID)).toBe('function-not-calculated XMATCH');
    expect(value('IF(TRUE,1,XLOOKUP(1,A1:A2,B1:B2))', GRID)).toBe('1');
  });

  test('a dynamic reference stays outside the subset without the connected engine', () => {
    expect(value('ROWS(OFFSET(A1,0,0,2,1))')).toBe('outside-subset dynamic-range');
    expect(value('AREAS(INDIRECT("A1"))')).toBe('outside-subset dynamic-range');
  });
});

describe('forms of the first set that differ from the subclause text', () => {
  test('MATCH: a match type outside -1, 0 and 1 is #VALUE!, where 18.17.7.204 gives #NUM!', () => {
    expect(value('MATCH(1,{1,2},2)')).toBe('#VALUE!');
    expect(value('MATCH(1,{1,2},-2)')).toBe('#VALUE!');
  });

  test('MATCH: an empty match type is an exact match', () => {
    expect(value('MATCH(3,A1:A3,)', column([5, 3, 1]))).toBe('2');
  });

  test('approximate matches need strictly sorted keys of one type', () => {
    expect(value('MATCH(4,A1:A3,1)', column([1, 5, 3]))).toBe('unsorted-lookup');
    expect(value('VLOOKUP(4,A1:B3,2)', column([1, 3, 3]))).toBe('unsorted-lookup');
  });

  test('several areas and an array alone are not calculated', () => {
    expect(value('VLOOKUP(1,(A1:B2,C1:D2),2)', GRID)).toBe('function-not-calculated VLOOKUP');
    expect(value('MATCH(1,(A1:A2,B1:B2),0)', GRID)).toBe('function-not-calculated MATCH');
    expect(value('INDEX({1,2})')).toBe('function-not-calculated INDEX');
  });

  test('VLOOKUP: the bounds of col-index-num follow 18.17.7.343', () => {
    expect(value('VLOOKUP(5,A1:B5,3)', GRID)).toBe('#REF!');
    expect(value('VLOOKUP(5,A1:B5,0)', GRID)).toBe('#VALUE!');
  });

  test('CHOOSE and INDEX compose: the chosen reference gives INDEX a table', () => {
    expect(value('INDEX(CHOOSE(2,A1:A5,B1:B5),3)', GRID)).toBe('"a"');
    expect(value('MATCH("c",CHOOSE(1,A9:E9,A8:E8),0)', GRID)).toBe('3');
  });
});
