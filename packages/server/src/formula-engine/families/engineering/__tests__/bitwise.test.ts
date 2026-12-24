/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The bit extension names. ECMA-376 has no subclause for them: each expectation is the
// bit operation worked by hand on the binary digits of its inputs.
import { describe, expect, test } from 'bun:test';
import { run, SHARED, value } from './engineering-eval';

const on = { options: { extensions: true }, cells: SHARED };

describe('bit operations on integers from 0 to 2^48 - 1', () => {
  test.each([
    // 1100 and 1010.
    ['BITAND(12,10)', '8'],
    ['BITOR(12,10)', '14'],
    ['BITXOR(12,10)', '6'],
    ['BITLSHIFT(3,4)', '48'],
    ['BITRSHIFT(48,4)', '3'],
    ['BITRSHIFT(7,1)', '3'],
    ['BITRSHIFT(5,53)', '0'],
    ['BITLSHIFT(0,53)', '0'],
    // 2^48 - 1 has 48 one bits; 2^47 is the top bit.
    ['BITAND(281474976710655,140737488355328)', '140737488355328'],
    ['BITXOR(281474976710655,140737488355328)', '140737488355327'],
    ['BITOR(16777216,1)', '16777217'],
    ['BITLSHIFT(1,47)', '140737488355328'],
    // Digit text, a logical value and a blank convert as numbers.
    ['BITAND(Z3,3)', '2'],
    ['BITOR(Z2,Z1)', '1'],
    ['BITAND(Z5,1)', '#N/A'],
    ['BITAND("x",1)', '#VALUE!'],
  ])('%s is %s', (formula, expected) => {
    expect(value(formula, on)).toBe(expected);
  });
});

describe('every other input is not calculated', () => {
  test.each([
    'BITAND(-1,1)',
    'BITAND(1.5,1)',
    'BITOR(281474976710656,1)',
    'BITLSHIFT(1,48)',
    'BITLSHIFT(1,-1)',
    'BITRSHIFT(1,54)',
    'BITRSHIFT(1,0.5)',
  ])('%s', (formula) => {
    const name = formula.slice(0, formula.indexOf('('));
    expect(value(formula, on)).toBe(`function-not-calculated ${name}`);
  });

  test('without the option, the names are not calculated', () => {
    expect(value('BITAND(1,1)')).toBe('function-not-calculated BITAND');
    expect(value('_xlfn.BITXOR(1,1)')).toBe('function-not-calculated BITXOR');
  });

  test('a run that passes its step cap stops with no result', () => {
    expect(run('BITAND(1,1)', { ...on, limits: { maxRunSteps: 2 } }).value).toBe('limit');
  });
});
