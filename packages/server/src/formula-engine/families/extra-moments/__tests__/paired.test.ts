/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// COVARIANCE.P, COVARIANCE.S and FORECAST.LINEAR: values checked against exact rational
// arithmetic and the examples of the nearest predefined functions (ECMA-376 Part 1, 18.17.7.63
// and 18.17.7.126), the reading of the sets, the stated errors and the refusals.
import { describe, expect, test } from 'bun:test';
import {
  BOTH,
  calc,
  div,
  exact,
  expectAll,
  expectRelative,
  GRID,
  mean,
  mul,
  ratio,
  sub,
  sum,
  toNumber,
  value,
  add,
  type Ratio,
} from './eval';

const NOT = (name: string) => `function-not-calculated ${name}`;

/** The doubles of a list of decimal texts, as the formula reads its literals, exactly. */
const exactList = (texts: readonly string[]) => texts.map((t) => exact(Number(t)));

/** The exact covariance of two lists with `n - lost` as the divisor. */
function exactCovariance(xs: readonly Ratio[], ys: readonly Ratio[], lost: 0 | 1): Ratio {
  const mx = mean(xs);
  const my = mean(ys);
  const sxy = sum(xs, (x, i) => mul(sub(x, mx), sub(ys[i]!, my)));
  return div(sxy, ratio(BigInt(xs.length - lost)));
}

/** The exact value at `x` of the least-squares line of the known pairs. */
function exactForecast(x: Ratio, ys: readonly Ratio[], xs: readonly Ratio[]): Ratio {
  const mx = mean(xs);
  const my = mean(ys);
  const sxy = sum(xs, (v, i) => mul(sub(v, mx), sub(ys[i]!, my)));
  const sxx = sum(xs, (v) => mul(sub(v, mx), sub(v, mx)));
  const b = div(sxy, sxx);
  return add(sub(my, mul(b, mx)), mul(b, x));
}

/** An array constant of one row. */
const row = (texts: readonly string[]) => `{${texts.join(',')}}`;

describe('COVARIANCE.P and COVARIANCE.S', () => {
  test('the example of COVAR (18.17.7.63), rounded at its last digit, and its exact value', () => {
    const x = ['2.532', '5.621', '2.1', '3.4'];
    const y = ['5.32', '2.765', '5.2', '6.7'];
    const formula = 'COVARIANCE.P({2.532,5.621;2.1,3.4},{5.32,2.765;5.2,6.7})';
    expect(Math.abs(Number(value(formula)) - -1.375374)).toBeLessThan(5e-7);
    const [xs, ys] = [exactList(x), exactList(y)];
    expectRelative(formula, toNumber(exactCovariance(xs, ys, 0)), 1e-12);
    expectRelative(
      'COVARIANCE.S({2.532,5.621;2.1,3.4},{5.32,2.765;5.2,6.7})',
      toNumber(exactCovariance(xs, ys, 1)),
      1e-12
    );
  });

  test('values against exact rational arithmetic', () => {
    const sets: [string[], string[]][] = [
      [
        ['0.1', '0.2', '0.3', '0.4', '0.5'],
        ['-1.5', '2.25', '0.125', '7', '-3.75'],
      ],
      [
        ['123456789.123', '123456789.124', '123456789.126', '123456789.13'],
        ['-0.001', '0.002', '0.0035', '-0.0005'],
      ],
      [
        ['1', '1', '2', '3', '5', '8', '13'],
        ['13', '8', '5', '3', '2', '1', '1'],
      ],
    ];
    for (const [x, y] of sets) {
      const [xs, ys] = [exactList(x), exactList(y)];
      const args = `${row(x)},${row(y)}`;
      expectRelative(`COVARIANCE.P(${args})`, toNumber(exactCovariance(xs, ys, 0)), 1e-12);
      expectRelative(`COVARIANCE.S(${args})`, toNumber(exactCovariance(xs, ys, 1)), 1e-12);
    }
  });

  test('a large common offset keeps the deviations exact', () => {
    expectAll([
      [
        'COVARIANCE.P({1000000001,1000000002,1000000003},{2000000002,2000000004,2000000006})',
        String(4 / 3),
      ],
      ['COVARIANCE.S({1000000001,1000000002,1000000003},{5,5,8})', '1.5'],
      ['COVARIANCE.P({7,7,7},{1,2,3})', '0'],
    ]);
  });

  test('a product sum past the double range is #NUM!', () => {
    expect(value('COVARIANCE.P({1E200,-1E200},{1E200,-1E200})')).toBe('#NUM!');
    expectRelative('COVARIANCE.P({1E150,-1E150},{1E150,-1E150})', 1e300, 1e-15);
  });

  test('inside a set only numbers count, paired by position', () => {
    // A1:A5 = 1, 3, 5, 7, 9; B1:B5 = 2, 4, 6, 8, 10; C1:C3 = 1, "a", 3; D1 = 2, D2 no cell,
    // D3 = 6; X1:X9 no cell.
    expectAll([
      ['COVARIANCE.P(A1:A5,B1:B5)', '8'],
      ['COVARIANCE.S(A1:A5,B1:B5)', '10'],
      ['COVARIANCE.P(C1:C3,D1:D3)', '2'],
      ['COVARIANCE.S(C1:C3,D1:D3)', '4'],
      ['COVARIANCE.P({1,"a",TRUE,3},{2,"b",FALSE,6})', '2'],
      ['COVARIANCE.P(5,7)', '0'],
    ]);
  });

  test('an error inside a set, or in its place, stops the call', () => {
    // F1:F3 = 1, #DIV/0!, 3; Z5 = #N/A.
    expectAll([
      ['COVARIANCE.P(F1:F3,A1:A3)', '#DIV/0!'],
      ['COVARIANCE.S(A1:A3,{1,#N/A,3})', '#N/A'],
      ['COVARIANCE.P(Z5,1)', '#N/A'],
      ['COVARIANCE.P(1/0,"x")', '#DIV/0!'],
    ]);
  });

  test('unspecified cases are not calculated', () => {
    // C1:C3 and Y1:Y3 (1, 2, 3): C2 holds text where Y2 holds a number.
    expectAll([
      ['COVARIANCE.P(A1:A5,B1:B4)', NOT('COVARIANCE.P')],
      ['COVARIANCE.S({1,2,3},{1,2})', NOT('COVARIANCE.S')],
      ['COVARIANCE.P({1,2,3},{1;2;3})', NOT('COVARIANCE.P')],
      ['COVARIANCE.P(X1:X3,X4:X6)', NOT('COVARIANCE.P')],
      ['COVARIANCE.P(C1:C3,Y1:Y3)', NOT('COVARIANCE.P')],
      ['COVARIANCE.S(5,7)', NOT('COVARIANCE.S')],
      ['COVARIANCE.S(C1:C2,D1:D2)', NOT('COVARIANCE.S')],
      ['COVARIANCE.P(TRUE,1)', NOT('COVARIANCE.P')],
      ['COVARIANCE.P("1",1)', NOT('COVARIANCE.P')],
      ['COVARIANCE.P((A1:A2,A3:A4),B1:B4)', NOT('COVARIANCE.P')],
    ]);
  });
});

describe('FORECAST.LINEAR', () => {
  test('the example of FORECAST (18.17.7.126), rounded at its last digit, and its exact value', () => {
    const ys = ['6', '7', '9', '15', '21'];
    const xs = ['20', '28', '31', '38', '40'];
    const formula = `FORECAST.LINEAR(30,${row(ys)},${row(xs)})`;
    expect(Math.abs(Number(value(formula)) - 10.60725309)).toBeLessThan(5e-9);
    const want = exactForecast(ratio(30n), exactList(ys), exactList(xs));
    expectRelative(formula, toNumber(want), 1e-12);
  });

  test('values against exact rational arithmetic', () => {
    const cases: [string, string[], string[]][] = [
      ['2.5', ['0.1', '0.4', '0.35', '0.8'], ['1', '2', '3', '4']],
      ['-17.125', ['3', '-1', '4', '1', '-5', '9'], ['2.6', '5.3', '5.8', '9.7', '9.3', '2.3']],
      ['123456789.2', ['1', '2', '4'], ['123456789.123', '123456789.124', '123456789.126']],
    ];
    for (const [x, ys, xs] of cases) {
      const want = exactForecast(exact(Number(x)), exactList(ys), exactList(xs));
      expectRelative(`FORECAST.LINEAR(${x},${row(ys)},${row(xs)})`, toNumber(want), 1e-11);
    }
  });

  test('the line of the grid, and the reading of x', () => {
    // B = A + 1, so the line from A to B is x + 1, and from B to A it is x - 1.
    expectAll([
      ['FORECAST.LINEAR(4,B1:B5,A1:A5)', '5'],
      ['FORECAST.LINEAR(4,A1:A5,B1:B5)', '3'],
      ['FORECAST.LINEAR("30",A1:A5,B1:B5)', '29'],
      ['FORECAST.LINEAR(TRUE,A1:A5,B1:B5)', '0'],
      ['FORECAST.LINEAR(Z1,A1:A5,B1:B5)', '-1'],
      ['FORECAST.LINEAR("abc",A1:A5,B1:B5)', '#VALUE!'],
      ['FORECAST.LINEAR(Z5,A1:A5,B1:B5)', '#N/A'],
      ['FORECAST.LINEAR(1,F1:F3,A1:A3)', '#DIV/0!'],
    ]);
  });

  test('unspecified cases are not calculated', () => {
    expectAll([
      ['FORECAST.LINEAR(1,{1,2,3},{4,4,4})', NOT('FORECAST.LINEAR')],
      ['FORECAST.LINEAR(1,5,7)', NOT('FORECAST.LINEAR')],
      ['FORECAST.LINEAR(1,{1,2,3},{1,2})', NOT('FORECAST.LINEAR')],
      ['FORECAST.LINEAR(1,X1:X3,X4:X6)', NOT('FORECAST.LINEAR')],
      ['FORECAST.LINEAR(1,Y1:Y3,C1:C3)', NOT('FORECAST.LINEAR')],
      ['FORECAST.LINEAR(1,"1",{1})', NOT('FORECAST.LINEAR')],
    ]);
  });
});

describe('the predefined names', () => {
  test('the same values as COVAR and FORECAST in every case that both calculate', () => {
    const sets = [
      'A1:A5,B1:B5',
      'C1:C3,D1:D3',
      '{2.532,5.621;2.1,3.4},{5.32,2.765;5.2,6.7}',
      '{6,7,9,15,21},{20,28,31,38,40}',
      'F1:F3,A1:A3',
      '{1,"a",TRUE,3},{2,"b",FALSE,6}',
    ];
    for (const set of sets) {
      for (const [extension, predefined] of [
        [`COVARIANCE.P(${set})`, `COVAR(${set})`],
        [`FORECAST.LINEAR(30,${set})`, `FORECAST(30,${set})`],
      ] as const) {
        const a = calc(extension, GRID, undefined, BOTH).value;
        const b = calc(predefined, GRID, undefined, BOTH).value;
        expect([extension, a]).toEqual([extension, b]);
      }
    }
  });

  test('cases that the predefined subclauses leave unspecified are refused under both names', () => {
    const cases: [string, string, string][] = [
      ['COVAR', 'COVARIANCE.P', '({1,2,3},{1,2})'],
      ['FORECAST', 'FORECAST.LINEAR', '(1,{1,2,3},{1,2})'],
      ['FORECAST', 'FORECAST.LINEAR', '(1,{1,2,3},{4,4,4})'],
    ];
    for (const [predefined, extension, args] of cases)
      for (const name of [predefined, extension])
        expect(calc(name + args, GRID, undefined, BOTH).value).toBe(NOT(name));
  });
});
