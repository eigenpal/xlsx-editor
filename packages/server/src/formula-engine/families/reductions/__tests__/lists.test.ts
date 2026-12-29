/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// PRODUCT (18.17.7.261) and SUMSQ (18.17.7.310). Expected values are literals: the subclause
// examples and hand products.
import { describe, expect, test } from 'bun:test';
import { Product } from '../lists';
import { GRID, run, value } from './reduce-eval';

describe('PRODUCT', () => {
  test('gives the subclause examples', () => {
    expect(value('PRODUCT(1)')).toBe('1');
    expect(value('PRODUCT(1,2,3,4,5)')).toBe('120');
    expect(value('PRODUCT({1,2;3,4})')).toBe('24');
    // The subclause counts the text of a number written in the list.
    expect(value('PRODUCT({2,3},4,"5")')).toBe('120');
  });

  test('counts the numbers of the grid', () => {
    expect(value('PRODUCT(2,3)', GRID)).toBe('6');
    expect(value('PRODUCT(A1:A5)', GRID)).toBe('945');
    expect(value('PRODUCT(A1:A5,A8:E8)', GRID)).toBe('893025');
    // A cell with no value, text and the text of a number in a reference are ignored.
    expect(value('PRODUCT(Z1,3)', GRID)).toBe('3');
    expect(value('PRODUCT(Z3,3)', GRID)).toBe('3');
    expect(value('PRODUCT(2,Z4)', GRID)).toBe('2');
    expect(value('PRODUCT(Y1:Y3,3)', GRID)).toBe('18');
    expect(value('PRODUCT(2,Y1:Y3)', GRID)).toBe('12');
    expect(value('PRODUCT(Z5,3)', GRID)).toBe('#N/A');
    expect(value('PRODUCT(2,Z5)', GRID)).toBe('#N/A');
  });

  test('ignores a logical value in a reference, as the subclause states', () => {
    // Z2 holds TRUE.
    expect(value('PRODUCT(Z2,3)', GRID)).toBe('3');
    // Written directly, a logical value and the text of a number count.
    expect(value('PRODUCT(TRUE,"2")')).toBe('2');
  });

  test('refuses a list with no number: no evidence gives its product', () => {
    for (const range of ['B1:B5', 'Z1:Z4', 'Z1'])
      expect(value(`PRODUCT(${range})`, GRID)).toBe('function-not-calculated PRODUCT');
    expect(value('PRODUCT(B1:B5,0)', GRID)).toBe('0');
  });

  test('keeps a product inside the double range when a step passes it', () => {
    expect(value('PRODUCT(1E200,1E200,1E-300)')).toBe('1e+100');
    expect(value('PRODUCT(1E200,1E200)')).toBe('#NUM!');
    expect(value('PRODUCT(1E-200,1E-200)')).toBe('0');
    expect(value('PRODUCT(-1E200,1E200,-1E-300)')).toBe('1e+100');
    expect(value('PRODUCT(0,1E308,1E308)')).toBe('0');
    // One large or small factor on a large or small running product.
    expect(Number(value('PRODUCT(1E150,1E300,1E-300,1E-140)')) / 1e10).toBeCloseTo(1, 12);
    expect(Number(value('PRODUCT(1E-150,1E-300,1E300,1E140)')) / 1e-10).toBeCloseTo(1, 12);
    const p = new Product();
    for (const n of [2 ** 600, 2 ** 600, 2 ** -1000, 2 ** -100]) p.multiply(n);
    expect(p.value()).toBe(2 ** 100);
  });

  test('stops at the first error and evaluates nothing after it', () => {
    expect(value('PRODUCT(1,#DIV/0!,#N/A)')).toBe('#DIV/0!');
    expect(value('PRODUCT({1,#REF!},#N/A)')).toBe('#REF!');
    expect(value('PRODUCT(A1:A2,1)', { A1: 1, A2: { error: '#NUM!' } })).toBe('#NUM!');
    expect(value('PRODUCT("x")')).toBe('#VALUE!');
    // A text whose number depends on the locale is not converted.
    expect(value('PRODUCT("1,5")')).toBe('text-conversion');
  });
});

describe('SUMSQ', () => {
  test('gives the subclause examples', () => {
    expect(value('SUMSQ(2)')).toBe('4');
    // 2.5^2 + 3.6^2 = 19.21, and with 2.4^2 it is 24.97, as doubles.
    expect(Number(value('SUMSQ(2.5,-3.6)'))).toBeCloseTo(19.21, 12);
    expect(Number(value('SUMSQ({2.5,-3.6},2.4)'))).toBeCloseTo(24.97, 12);
  });

  test('counts the numbers of the grid', () => {
    expect(value('SUMSQ(3,4)', GRID)).toBe('25');
    expect(value('SUMSQ(A1:A5)', GRID)).toBe('165');
    expect(value('SUMSQ(Z1,4)', GRID)).toBe('16');
    expect(value('SUMSQ(Z3,4)', GRID)).toBe('16');
    expect(value('SUMSQ(3,Z4)', GRID)).toBe('9');
    expect(value('SUMSQ(Y1:Y3,4)', GRID)).toBe('30');
    expect(value('SUMSQ(3,Y1:Y3)', GRID)).toBe('23');
    expect(value('SUMSQ(Z5,4)', GRID)).toBe('#N/A');
    expect(value('SUMSQ("x")')).toBe('#VALUE!');
  });

  test('ignores a logical value in a reference, as the subclause states', () => {
    // Z2 holds TRUE, which adds nothing to the sum.
    expect(value('SUMSQ(Z2,4)', GRID)).toBe('16');
    expect(value('SUMSQ(3,Z2)', GRID)).toBe('9');
    expect(value('SUMSQ(Z2:Z4)', GRID)).toBe('0');
    expect(value('SUMSQ(TRUE,"2")')).toBe('5');
  });

  test('is #NUM! past the double range', () => {
    expect(value('SUMSQ(1E200)')).toBe('#NUM!');
    expect(Number(value('SUMSQ(9E153,9E153)')) / 1.62e308).toBeCloseTo(1, 12);
    expect(value('SUMSQ(1.5E154,1.5E154)')).toBe('#NUM!');
  });
});

describe('the work of a list reduction', () => {
  test('counts the existing cells of a reference, never the size of its area', () => {
    const sparse = { A1: 2, A500000: 3, A1048576: 4 };
    const whole = run('PRODUCT(A:A)', sparse);
    expect(whole.value).toBe('24');
    expect(whole.steps).toBeLessThan(20);
    expect(run('SUMSQ(A:A)', sparse).steps).toBe(whole.steps);
  });

  test('counts each code unit of a supplied text', () => {
    const short = run('PRODUCT("2")');
    const long = run('PRODUCT("0000000002")');
    expect(short.value).toBe('2');
    expect(long.value).toBe('2');
    expect(long.steps - short.steps).toBe(9);
  });

  test('stops at the step cap with no part of a result', () => {
    const cells: Record<string, number> = {};
    for (let i = 1; i <= 40; i += 1) cells[`A${i}`] = 1;
    expect(value('PRODUCT(A1:A40)', cells, { limits: { maxRunSteps: 20 } })).toBe('limit');
    expect(value('SUMSQ(A1:A40)', cells, { limits: { maxRunSteps: 20 } })).toBe('limit');
    expect(value('PRODUCT(A1:A40)', cells, { limits: { maxRunSteps: 200 } })).toBe('1');
  });
});
