/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// STDEV.S, STDEV.P, VAR.S, VAR.P and SKEW.P: values checked against exact rational arithmetic
// and the examples of the nearest predefined functions (ECMA-376 Part 1, 18.17.7.292,
// 18.17.7.299, 18.17.7.301, 18.17.7.338 and 18.17.7.340), the value rules, the accuracy guards,
// the stated errors and the refusals.
import { describe, expect, test } from 'bun:test';
import {
  BOTH,
  calc,
  exact,
  expectAll,
  expectRelative,
  GRID,
  mean,
  ratio,
  sub,
  sum,
  mul,
  div,
  toNumber,
  value,
  type Ratio,
} from './eval';

/**
 * The exact sample (`lost` 1) or population variance of the doubles of a list of decimal texts:
 * each text reads to its double, as the formula reads its literal, and the rest is exact.
 */
function exactVariance(texts: readonly string[], lost: 0 | 1): Ratio {
  const list = texts.map((t) => exact(Number(t)));
  const m = mean(list);
  const d2 = sum(list, (r) => mul(sub(r, m), sub(r, m)));
  return div(d2, ratio(BigInt(list.length - lost)));
}

const NOT = (name: string) => `function-not-calculated ${name}`;

describe('variances and standard deviations', () => {
  test('the examples of the predefined functions', () => {
    // Each example is rounded at its last digit.
    const data = '123,134,143,173,112,109';
    expect(Math.abs(Number(value(`STDEV.S(${data})`)) - 23.72902583)).toBeLessThan(5e-9);
    expect(Math.abs(Number(value(`STDEV.P(${data})`)) - 21.66153785)).toBeLessThan(5e-9);
    // The mean 1260.2 is not a double, so a result can be one unit in the last place away.
    expectRelative('VAR.S(1202,1220,1323,1254,1302)', 2683.2, 1e-15);
    expectRelative('VAR.P(1202,1220,1323,1254,1302)', 2146.56, 1e-15);
  });

  test('values against exact rational arithmetic', () => {
    const sets = [
      ['0.1', '0.2', '0.3', '0.4'],
      ['-7.25', '3.5', '1e3'.replace('1e3', '1000'), '0.001', '-42'],
      ['123456789.123', '123456789.124', '123456789.126'],
      ['1', '1', '2', '3', '5', '8', '13', '21', '34', '55'],
    ];
    for (const set of sets) {
      const args = set.join(',');
      for (const lost of [0, 1] as const) {
        const v = toNumber(exactVariance(set, lost));
        const suffix = lost ? 'S' : 'P';
        expectRelative(`VAR.${suffix}(${args})`, v, 1e-12);
        expectRelative(`STDEV.${suffix}(${args})`, Math.sqrt(v), 1e-12);
      }
    }
  });

  test('a large common offset keeps the deviations exact', () => {
    expectAll([
      ['VAR.S(1000000001,1000000002,1000000003)', '1'],
      ['VAR.P(1000000000000001,1000000000000003)', '1'],
      ['STDEV.S(4000000000000002,4000000000000006)', String(Math.sqrt(8))],
      ['VAR.S(7,7,7,7)', '0'],
      ['STDEV.P(-3.5,-3.5)', '0'],
    ]);
  });

  test('a sum of squares past the double range is scaled; a result past it is #NUM!', () => {
    expectAll([
      ['STDEV.P(1E200,-1E200)', '1e+200'],
      ['STDEV.S(1E200,-1E200)', String(Math.SQRT2 * 1e200)],
      ['VAR.P(1E200,-1E200)', '#NUM!'],
      ['VAR.P(1E154,-1E154)', '1e+308'],
    ]);
  });

  test('values written in the list count; inside a reference or an array, only numbers', () => {
    // The grid: A1:A5 = 1, 3, 5, 7, 9; C1:C3 = 1, "a", 3; E1:E3 = TRUE, 2, 3; F1:F3 = 1,
    // #DIV/0!, 3; G1:G3 = "4", 1, 2; Z1 no cell; Z2 TRUE; Z3 "2"; Z4 "x"; Z5 #N/A.
    expectAll([
      ['VAR.S(A1:A5)', '10'],
      ['VAR.P(A1:A5)', '8'],
      ['VAR.S(C1:C3)', '2'],
      ['VAR.S(E1:E3)', '0.5'],
      ['VAR.S(G1:G3)', '0.5'],
      ['VAR.S({1,"a",TRUE,3})', '2'],
      ['VAR.S(TRUE,3)', '2'],
      ['VAR.S("1",3)', '2'],
      ['VAR.S(1,3,Z1)', '2'],
      ['VAR.S(1,3,Z2)', '2'],
      ['VAR.S(1,3,Z3)', '2'],
      ['VAR.S(1,"x")', '#VALUE!'],
      ['VAR.S(1,#N/A)', '#N/A'],
      ['VAR.S(1,1/0,Z5)', '#DIV/0!'],
      ['STDEV.P(1,"1.5")', 'text-conversion'],
    ]);
  });

  test('an error inside a reference or an array is not calculated, and never ignored', () => {
    for (const name of ['STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P'])
      expectAll([
        [`${name}(F1:F3)`, NOT(name)],
        [`${name}(1,2,Z5)`, NOT(name)],
        [`${name}({10,#N/A,20})`, NOT(name)],
      ]);
    // The rule of the predefined functions is stated for them alone.
    expect(calc('STDEV(F1:F3)', GRID, undefined, BOTH).value).toBe(String(Math.SQRT2));
  });

  test('the stated #DIV/0!: a sample of one number or fewer, a population of none', () => {
    expectAll([
      ['VAR.S(5)', '#DIV/0!'],
      ['STDEV.S(A1)', '#DIV/0!'],
      ['STDEV.S(Z1:Z4)', '#DIV/0!'],
      ['VAR.P(Z1)', '#DIV/0!'],
      ['STDEV.P(C2)', '#DIV/0!'],
      ['VAR.P(5)', '0'],
      ['STDEV.P(A1)', '0'],
    ]);
  });

  test('the same values as the predefined names over lists with no error value', () => {
    const lists = [
      'A1:A5',
      'A1:A5,B1:B5',
      'C1:C3,E1:E3,G1:G3',
      '{1,"a",TRUE,3},2',
      'TRUE,"4",7',
      '5',
      'Z1:Z4',
      '1,"x"',
      '1E200,-1E200',
    ];
    const pairs = [
      ['STDEV.S', 'STDEV'],
      ['STDEV.P', 'STDEVP'],
      ['VAR.S', 'VAR'],
      ['VAR.P', 'VARP'],
    ];
    for (const list of lists)
      for (const [extension, predefined] of pairs) {
        const a = calc(`${extension}(${list})`, GRID, undefined, BOTH).value;
        const b = calc(`${predefined}(${list})`, GRID, undefined, BOTH).value;
        expect([extension, list, a]).toEqual([extension, list, b]);
      }
  });
});

describe('SKEW.P', () => {
  test('the population form of the example of SKEW (18.17.7.292)', () => {
    // SKEW of these 10 numbers is 0.359543071 (rounded); the population form is
    // SKEW * (n - 2) / sqrt(n (n - 1)).
    const data = '3,4,5,2,3,4,5,6,4,7';
    const got = Number(value(`SKEW.P(${data})`));
    expect(Math.abs(got - (0.359543071 * 8) / Math.sqrt(90))).toBeLessThan(5e-10);
    const sample = Number(calc(`SKEW(${data})`, GRID, undefined, BOTH).value);
    expect(Math.abs(got - (sample * 8) / Math.sqrt(90))).toBeLessThan(1e-15);
  });

  test('values against exact third and second moments', () => {
    // [data, exact sum d^3 / n, exact sum d^2 / n] of the doubles of the data
    const cases: [string, Ratio, Ratio][] = [];
    for (const set of [
      ['1', '2', '3', '10'],
      ['1', '-1', '1'],
      ['0.5', '0.25', '8', '-3', '2'],
      ['100000000.5', '100000001.5', '100000004.5'],
    ]) {
      const list = set.map((t) => exact(Number(t)));
      const m = mean(list);
      const n = ratio(BigInt(list.length));
      const m3 = div(
        sum(list, (r) => mul(mul(sub(r, m), sub(r, m)), sub(r, m))),
        n
      );
      const m2 = div(
        sum(list, (r) => mul(sub(r, m), sub(r, m))),
        n
      );
      cases.push([set.join(','), m3, m2]);
    }
    for (const [data, m3, m2] of cases)
      expectRelative(`SKEW.P(${data})`, toNumber(m3) / toNumber(m2) ** 1.5, 1e-12);
    expectAll([
      ['SKEW.P(1,2)', '0'],
      ['SKEW.P(-5,5,0)', '0'],
    ]);
  });

  test('deviations past the double range or below it are scaled first', () => {
    expectRelative('SKEW.P(1E200,-1E200,1E200)', -Math.SQRT1_2, 1e-14);
    const small = Number(value('SKEW.P(1,2,4)'));
    expectRelative('SKEW.P(1E-200,2E-200,4E-200)', small, 1e-12);
    expectRelative('SKEW.P(1E-170,2E-170,4E-170)', small, 1e-12);
  });

  test('the value rules of SKEW: an error inside a reference stops the call', () => {
    expectAll([
      ['SKEW.P(C1:C3,E1:E3)', value('SKEW.P(1,3,2,3)')],
      ['SKEW.P(F1:F3)', '#DIV/0!'],
      ['SKEW.P({1,2,#N/A})', '#N/A'],
      ['SKEW.P(TRUE,"4",7)', value('SKEW.P(1,4,7)')],
      ['SKEW.P(1,"x")', '#VALUE!'],
    ]);
  });

  test('no number and equal numbers have no stated value: not calculated', () => {
    expectAll([
      ['SKEW.P(X1:X9)', NOT('SKEW.P')],
      ['SKEW.P(5)', NOT('SKEW.P')],
      ['SKEW.P(3,3,3)', NOT('SKEW.P')],
      ['SKEW.P(C2)', NOT('SKEW.P')],
    ]);
  });
});
