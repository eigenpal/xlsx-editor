/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// RAND and RANDBETWEEN of the arithmetic family, from a sample that the test supplies as the host.
import { describe, expect, test } from 'bun:test';
import type { CellRef } from '../../../source';
import { run } from './eval';

/** A host sample: a fixed number for each cell, from its position only. */
const fixed = (u: number) => ({ sample: () => u });
const calc = (text: string, family?: { sample?: (position: CellRef) => number }) =>
  run(text, family ? { family } : {}).value;

describe('arithmetic family: RAND and RANDBETWEEN', () => {
  test('RAND is the sample of the cell, and is refused with no sample in [0, 1)', () => {
    expect(calc('RAND()', fixed(0.25))).toBe('0.25');
    expect(calc('RAND()', fixed(0))).toBe('0');
    expect(calc('RAND()')).toBe('function-not-calculated RAND');
    expect(calc('RAND()', fixed(1))).toBe('function-not-calculated RAND');
    expect(calc('RAND()', fixed(-0.1))).toBe('function-not-calculated RAND');
    expect(calc('RAND()', fixed(Number.NaN))).toBe('function-not-calculated RAND');
    expect(calc('RAND(1)', fixed(0.5))).toBe('function-not-calculated RAND');
  });

  test('the sample comes from the position of the cell, and the same input gives the same value', () => {
    const seen: CellRef[] = [];
    const sample = (position: CellRef) => {
      seen.push(position);
      return (position.row * 16384 + position.col) / 1e6;
    };
    // S!H2 is row 1, column 7 (0-based).
    expect(calc('RAND()', { sample })).toBe('0.016391');
    expect(calc('RAND()', { sample })).toBe('0.016391');
    expect(seen).toEqual([
      { sheet: 'S', row: 1, col: 7 },
      { sheet: 'S', row: 1, col: 7 },
    ]);
    // One sample serves each call of the cell.
    expect(calc('RAND()-RAND()', { sample })).toBe('0');
    expect(calc('AND(RAND()>=0,RAND()<1)', { sample })).toBe('TRUE');
    expect(calc('INT(RAND())', { sample })).toBe('0');
  });

  test('RANDBETWEEN: lower + floor(sample * count), equal bounds, and bounds in the wrong order', () => {
    expect(calc('RANDBETWEEN(1,6)', fixed(0))).toBe('1');
    expect(calc('RANDBETWEEN(1,6)', fixed(0.5))).toBe('4');
    expect(calc('RANDBETWEEN(1,6)', fixed(0.999999))).toBe('6');
    expect(calc('RANDBETWEEN(-10,10)', fixed(0.5))).toBe('0');
    expect(calc('RANDBETWEEN(1,6)')).toBe('function-not-calculated RANDBETWEEN');
    // Equal bounds have one integer: no sample is needed.
    expect(calc('RANDBETWEEN(5,5)')).toBe('5');
    expect(calc('RANDBETWEEN(-2,-2)')).toBe('-2');
    expect(calc('RANDBETWEEN(Z1,Z1)')).toBe('0');
    // 18.17.7.268: lower-bound above upper-bound is #NUM!.
    expect(calc('RANDBETWEEN(3,1)', fixed(0.5))).toBe('#NUM!');
    expect(calc('RANDBETWEEN("x",1)', fixed(0.5))).toBe('#VALUE!');
    expect(calc('RANDBETWEEN(Z5,1)', fixed(0.5))).toBe('#N/A');
    // A bound with a fraction, and a range of 2^53 integers or more, are refused.
    expect(calc('RANDBETWEEN(1.5,1.5)', fixed(0.5))).toBe('function-not-calculated RANDBETWEEN');
    expect(calc('RANDBETWEEN(0,9007199254740992)', fixed(0.5))).toBe(
      'function-not-calculated RANDBETWEEN'
    );
  });
});
