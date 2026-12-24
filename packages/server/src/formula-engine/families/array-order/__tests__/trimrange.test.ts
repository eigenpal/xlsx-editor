/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// TRIMRANGE through the connected functions of an evaluation. Its result is a reference, which
// INDEX and SUM read as any reference: the observed reads show the trimmed area.
import { describe, expect, test } from 'bun:test';
import { evalA, value } from './order-eval';

const NOT = 'function-not-calculated TRIMRANGE';
/** Values in B3:C5, inside A1:D8. */
const BLOCK = { B3: 1, C3: 2, B4: 3, C5: 4 };

describe('TRIMRANGE', () => {
  test('removes the empty outer rows and columns by default', () => {
    const r = evalA('SUM(TRIMRANGE(A1:D8))', BLOCK);
    expect(r.value).toBe('10');
    expect(r.reads).toEqual(['A1:D8', 'B3:C5']);
    expect(value('INDEX(TRIMRANGE(A1:D8),1,1)', BLOCK)).toBe('1');
    expect(value('INDEX(TRIMRANGE(A1:D8),3,2)', BLOCK)).toBe('4');
    expect(value('INDEX(TRIMRANGE(A1:D8),4,1)', BLOCK)).toBe('#REF!');
    expect(value('INDEX(TRIMRANGE(A1:D8),1,3)', BLOCK)).toBe('#REF!');
  });

  test('each mode keeps or removes the leading and trailing side', () => {
    const area = (text: string) => evalA(`SUM(${text})`, BLOCK).reads[1];
    expect(area('TRIMRANGE(A1:D8,0,0)')).toBe('A1:D8');
    expect(area('TRIMRANGE(A1:D8,1,0)')).toBe('A3:D8');
    expect(area('TRIMRANGE(A1:D8,2,0)')).toBe('A1:D5');
    expect(area('TRIMRANGE(A1:D8,3,0)')).toBe('A3:D5');
    expect(area('TRIMRANGE(A1:D8,0,1)')).toBe('B1:D8');
    expect(area('TRIMRANGE(A1:D8,0,2)')).toBe('A1:C8');
    expect(area('TRIMRANGE(A1:D8,,)')).toBe('B3:C5');
  });

  test('a whole column costs its existing cells only', () => {
    const r = evalA('SUM(TRIMRANGE(A:A))', { A5: 2, A9: 3 });
    expect(r.value).toBe('5');
    expect(r.reads).toEqual(['A1:A1048576', 'A5:A9']);
    expect(r.steps).toBeLessThan(40);
  });

  test('a text of no characters, no value, an array or a bad mode is refused', () => {
    expect(value('SUM(TRIMRANGE(A1:A3))', { A2: '' })).toBe(NOT);
    expect(value('SUM(TRIMRANGE(A1:A3))', {})).toBe(NOT);
    expect(value('SUM(TRIMRANGE({1,2}))')).toBe(NOT);
    expect(value('SUM(TRIMRANGE(5))')).toBe(NOT);
    expect(value('SUM(TRIMRANGE((A1:A2,B1:B2)))', BLOCK)).toBe(NOT);
    for (const mode of ['4', '-1', '1.5', '"1"', 'TRUE', '{1,2}'])
      expect(value(`SUM(TRIMRANGE(A1:D8,${mode}))`, BLOCK)).toBe(NOT);
    expect(value('SUM(TRIMRANGE(#REF!))')).toBe('#REF!');
    expect(evalA('TRIMRANGE(A1:D8)', BLOCK).reads).toEqual([]);
  });
});
