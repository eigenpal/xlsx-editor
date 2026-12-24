/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.5.3, 18.17.7.154, 18.17.7.160, 18.17.7.161
// and 18.17.7.163. Exercise coefficients outside the supported output
// text range separately from the writer cases.
import { expect, test } from 'bun:test';
import { div, sqrt } from '../complex';
import { run, value } from './engineering-eval';

test('a large complex quotient keeps an exact cancellation', () => {
  const z = div({ re: 1e308, im: 1e308 }, { re: 1e154, im: -1e154 });
  expect(z.re).toBe(0);
  expect(z.im).toBe(1e154);
});

test('the root of a subnormal imaginary number has two nonzero parts', () => {
  const z = sqrt({ re: 0, im: -Number.MIN_VALUE });
  expect(z.re).toBe(Math.SQRT1_2 * 2 ** -537);
  expect(z.im).toBe(-z.re);
});

test('the square root does not require a finite magnitude', () => {
  const z = sqrt({ re: 1.5e308, im: 1.5e308 });
  const s = z.re / 1e154,
    t = z.im / 1e154;
  expect(s * s - t * t).toBeCloseTo(1.5, 14);
  expect(2 * s * t).toBeCloseTo(1.5, 14);
});

test('the integer convention refuses ambiguous and oversized input text', () => {
  for (const input of [
    '0,5',
    '1,25+2j',
    '1000000000000000',
    '-1000000000000000i',
    '1+1000000000000000i',
  ]) {
    expect(value('IMREAL("' + input + '")')).toBe('text-conversion');
  }
});

test('a longer product charges for its width before multiplying', () => {
  const text = (factor: string) =>
    'IMPRODUCT(' +
    Array(80)
      .fill('"' + factor + '"')
      .join(',') +
    ')';
  const short = run(text('10000000000000'));
  const wide = run(text('99999999999999'));
  expect(wide.steps).toBeGreaterThan(short.steps);
  expect(value(text('99999999999999'), { limits: { maxRunSteps: short.steps } })).toBe('limit');
});

test('a zero product still inspects later errors', () => {
  expect(value('IMPRODUCT("0","bad")')).toBe('#NUM!');
});
