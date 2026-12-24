/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The map of the additional math family: exactly its 17 extension names, each a separate entry,
// and no name outside them. A call of a name outside the map stays `function-not-calculated`.
import { describe, expect, test } from 'bun:test';
import { entries } from '../index';
import { refused, run, value } from './eval';

const NAMES = [
  'ACOT',
  'ACOTH',
  'ARABIC',
  'BASE',
  'CEILING.MATH',
  'CEILING.PRECISE',
  'COMBINA',
  'COT',
  'COTH',
  'CSC',
  'CSCH',
  'DECIMAL',
  'FLOOR.MATH',
  'FLOOR.PRECISE',
  'PERCENTOF',
  'SEC',
  'SECH',
];

describe('additional math family: the map', () => {
  test('exactly the 17 names, in folded upper case', () => {
    expect([...entries().keys()].sort()).toEqual(NAMES);
  });

  test('each call returns a fresh map, so no caller can change another run', () => {
    expect(entries()).not.toBe(entries());
  });

  test('names that look similar are not calculated: no name is guessed', () => {
    for (const name of ['CEILING', 'FLOOR', 'ROMAN', 'COMBIN', 'ACOS', 'TAN', 'ISO.CEILING'])
      expect(value(`${name}(1,1)`)).toBe(refused(name));
    expect(value('CEILING.MATHS(1)')).toBe(refused('CEILING.MATHS'));
  });

  test('a stored prefix reaches the same entry: the parser removes it (design D2)', () => {
    // The entry cannot see the stored spelling; the register keeps it, apart from this map.
    expect(value('_xlfn.COT(1)')).toBe(value('COT(1)'));
    expect(value('_xlfn.CEILING.MATH(4.3)')).toBe('5');
  });

  test('every refusal is the closed reason with the function name (design D7)', () => {
    for (const name of NAMES) {
      const { result } = run(`${name}()`);
      expect(result).toMatchObject({
        kind: 'unsupported',
        reason: 'function-not-calculated',
        subject: name,
      });
    }
  });
});
