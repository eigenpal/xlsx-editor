/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// SERIESSUM and ROMAN of the arithmetic family. Each expected value is a literal: an example of the
// cited subclause, a sum that the formula of 18.17.7.288 gives, or a reading that the header of
// `series.ts` or `roman.ts` names.
import { describe, expect, test } from 'bun:test';
import { check, PROBES, run, value } from './eval';

describe('arithmetic family: SERIESSUM', () => {
  test('the sum of a power series over an array or a reference', () => {
    check([
      // 1*2^0 + 2*2^1 + 3*2^2 = 17
      ['SERIESSUM(2,0,1,{1,2,3})', 17],
      ['SERIESSUM(Z2,0,1,{1,2,3})', 6],
      ['SERIESSUM(Z3,0,1,{1,2,3})', 17],
      ['SERIESSUM(Y1:Y3,0,1,{1,2,3})', 17],
      ['SERIESSUM(2,Z1,1,{1,2,3})', 17],
      ['SERIESSUM(2,Z2,1,{1,2,3})', 34],
      ['SERIESSUM(2,Z3,1,{1,2,3})', 68],
      ['SERIESSUM(2,0,Z1,{1,2,3})', 6],
      ['SERIESSUM(2,0,Z2,{1,2,3})', 17],
      ['SERIESSUM(2,0,Z3,{1,2,3})', 57],
      ['SERIESSUM(2,0,1,A1:A5)', 227],
      ['SERIESSUM(2,0,1,{1,"a"})', 1],
      ['SERIESSUM(2,0,1,B1:B2)', 0],
      ['SERIESSUM(0,1,1,{1,2})', 0],
      ['SERIESSUM(2,0,1,{1;2})', 5],
      ['SERIESSUM(Z4,0,1,{1,2,3})', '#VALUE!'],
      ['SERIESSUM(Z5,0,1,{1,2,3})', '#N/A'],
      ['SERIESSUM(2,0,1,{1,#N/A})', '#N/A'],
      ['SERIESSUM(2,10000,1,{1})', '#NUM!'],
    ]);
  });

  test('the example of 18.17.7.288: an approximation to the cosine of pi/4', () => {
    const cells = { A1: 1, A2: -0.5, A3: 0.0416666666666667, A4: -0.00138888888888889 };
    const { result } = run('SERIESSUM(PI()/4,0,2,A1:A4)', { cells });
    expect('kind' in result && result.kind === 'number' && result.value.toPrecision(6)).toBe(
      '0.707103'
    );
  });

  test('readings with no evidence are refused', () => {
    // A skipped value before a number: 18.17.7.288 does not say whether it keeps its term.
    expect(value('SERIESSUM(2,0,1,{"a",1})')).toBe('function-not-calculated SERIESSUM');
    const gap = { C1: 1, C3: 1 };
    expect(run('SERIESSUM(2,0,1,C1:C3)', { cells: gap }).value).toBe(
      'function-not-calculated SERIESSUM'
    );
    // Empty cells after the last number change no term.
    const tail = { C1: 1, C2: 2 };
    expect(run('SERIESSUM(2,0,1,C1:C5)', { cells: tail }).value).toBe('5');
    expect(value('SERIESSUM(2,0,1,{1,TRUE})')).toBe('function-not-calculated SERIESSUM');
    expect(value('SERIESSUM(2,0,1,5)')).toBe('function-not-calculated SERIESSUM');
    expect(value('SERIESSUM(2,0,1,(A1:A2,A4))')).toBe('function-not-calculated SERIESSUM');
    // An input-value of 0 with a term power of 0 or less.
    expect(value('SERIESSUM(Z1,0,1,{1,2,3})')).toBe('function-not-calculated SERIESSUM');
    expect(value('SERIESSUM(0,-1,1,{1})')).toBe('function-not-calculated SERIESSUM');
  });

  test('each coefficient counts one step, and an unsupported coefficient stops the call', () => {
    const cells = { ...PROBES, A3: { f: 'B1' } };
    expect(run('SERIESSUM(2,0,1,A1:A5)', { cells }).value).toBe('input-not-calculated A3');
    const three = run('SERIESSUM(2,0,1,{1,2,3})').steps;
    const one = run('SERIESSUM(2,0,1,{1})').steps;
    // Two more items: one step each where the array is built, and one each where they are read.
    expect(three - one).toBe(4);
  });
});

describe('arithmetic family: ROMAN', () => {
  test('the examples of 18.17.7.277 and each form', () => {
    check([
      ['ROMAN(499,0)', '"CDXCIX"'],
      ['ROMAN(499,1)', '"LDVLIV"'],
      ['ROMAN(499,2)', '"XDIX"'],
      ['ROMAN(499,3)', '"VDIV"'],
      ['ROMAN(499,4)', '"ID"'],
      ['ROMAN(2013,0)', '"MMXIII"'],
      ['ROMAN(499)', '"CDXCIX"'],
      ['ROMAN(3999)', '"MMMCMXCIX"'],
      // The subclause gives no text for 0.
      ['ROMAN(0)', 'function-not-calculated ROMAN'],
      ['ROMAN(Z1,0)', 'function-not-calculated ROMAN'],
      ['ROMAN(Z2,0)', '"I"'],
      ['ROMAN(Z3,0)', '"II"'],
      ['ROMAN(Y1:Y3,0)', '"II"'],
      ['ROMAN(499,Z1)', '"CDXCIX"'],
      ['ROMAN(499,Z3)', '"XDIX"'],
      ['ROMAN(499,Y1:Y3)', '"XDIX"'],
      // The form table lists TRUE with 0 and FALSE with 4, also for a logical value in a cell.
      ['ROMAN(499,TRUE)', '"CDXCIX"'],
      ['ROMAN(499,Z2)', '"CDXCIX"'],
      ['ROMAN(499,1=1)', '"CDXCIX"'],
      ['ROMAN(499,FALSE)', '"ID"'],
      ['ROMAN(499,1=2)', '"ID"'],
      ['ROMAN(TRUE,1)', '"I"'],
      // Form 1 does not allow L before M or V before C, 20 times their value.
      ['ROMAN(949,1)', '"CMVLIV"'],
      ['ROMAN(950,1)', 'function-not-calculated ROMAN'],
      ['ROMAN(95,1)', 'function-not-calculated ROMAN'],
      ['ROMAN(1195,1)', 'function-not-calculated ROMAN'],
      ['ROMAN(95,2)', '"XCV"'],
      ['ROMAN(95,3)', '"VC"'],
      // The examples for 499 do not decide IC and IL in forms 2 and 3.
      ['ROMAN(99,2)', 'function-not-calculated ROMAN'],
      ['ROMAN(99,3)', 'function-not-calculated ROMAN'],
      ['ROMAN(49,2)', 'function-not-calculated ROMAN'],
      ['ROMAN(49,3)', 'function-not-calculated ROMAN'],
      ['ROMAN(1949,2)', 'function-not-calculated ROMAN'],
      ['ROMAN(3599,3)', 'function-not-calculated ROMAN'],
      ['ROMAN(98,2)', '"XCVIII"'],
      ['ROMAN(48,3)', '"VLIII"'],
      ['ROMAN(100,2)', '"C"'],
      ['ROMAN(99,0)', '"XCIX"'],
      ['ROMAN(49,1)', '"VLIV"'],
      ['ROMAN(99,4)', '"IC"'],
      ['ROMAN(49,4)', '"IL"'],
      // 18.17.7.277: a number below 0 or above 3999, and a form outside the list, are #VALUE!.
      ['ROMAN(-1)', '#VALUE!'],
      ['ROMAN(4000)', '#VALUE!'],
      ['ROMAN(499,5)', '#VALUE!'],
      ['ROMAN(499,-1)', '#VALUE!'],
      ['ROMAN(Z4,0)', '#VALUE!'],
      ['ROMAN(Z5,0)', '#N/A'],
      ['ROMAN(-0.5)', '#VALUE!'],
      ['ROMAN(3999.5)', '#VALUE!'],
      ['ROMAN(1.5)', 'function-not-calculated ROMAN'],
      ['ROMAN(499,1.5)', 'function-not-calculated ROMAN'],
      ['ROMAN(499,)', 'function-not-calculated ROMAN'],
    ]);
  });

  test('each written code unit counts one step, and a text result counts against the text cap', () => {
    // The call node, two argument nodes, and the 15 code units of MMMDCCCLXXXVIII.
    expect(run('ROMAN(3888,0)')).toMatchObject({ value: '"MMMDCCCLXXXVIII"', steps: 18 });
    expect(run('ROMAN(3888,0)', { limits: { maxRunSteps: 17 } }).value).toBe('limit');
    expect(run('ROMAN(3888,0)', { limits: { maxTextCodeUnits: 14 } }).value).toBe('limit');
  });
});
