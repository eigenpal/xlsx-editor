/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, row, check as evaluate } from './writer-functions';
const input = [
  {
    name: 'Inputs',
    rows: [1, 2, 3, 4].map((i) => row(i, [c('A' + i, i), c('B' + i, 2 * i)])).join(''),
  },
];
function check(formula: string, wanted: number, tolerance = 0) {
  evaluate(formula, wanted, input, tolerance);
}

// ECMA-376 Part 1, 18.17.7.17.
test('The AVEDEV function uses the supplied observations', () => {
  check('AVEDEV(Inputs!A1:A4)', 1);
});

// ECMA-376 Part 1, 18.17.7.49.
test('The CORREL function uses the supplied observations', () => {
  check('CORREL(Inputs!A1:A4,Inputs!B1:B4)', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.89.
test('The DEVSQ function uses the supplied observations', () => {
  check('DEVSQ(Inputs!A1:A4)', 5);
});

// ECMA-376 Part 1, 18.17.7.122.
test('The FISHER function uses the supplied observations', () => {
  check('FISHER(0)', 0);
});

// ECMA-376 Part 1, 18.17.7.123.
test('The FISHERINV function uses the supplied observations', () => {
  check('FISHERINV(0)', 0);
});

// ECMA-376 Part 1, 18.17.7.126.
test('The FORECAST function uses the supplied observations', () => {
  check('FORECAST(5,Inputs!B1:B4,Inputs!A1:A4)', 10, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.127.
test('The FREQUENCY function uses the supplied observations', () => {
  check('INDEX(FREQUENCY(Inputs!A1:A4,{2,3}),1,1)', 2);
});

// ECMA-376 Part 1, 18.17.7.135.
test('The GEOMEAN function uses the supplied observations', () => {
  check('GEOMEAN(2,8)', 4, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.138.
test('The GROWTH function uses the supplied observations', () => {
  check('INDEX(GROWTH({2;4;8},Inputs!A1:A3,4),1,1)', 16, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.139.
test('The HARMEAN function uses the supplied observations', () => {
  check('HARMEAN(2,6)', 3, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.170.
test('The INTERCEPT function uses the supplied observations', () => {
  check('INTERCEPT(Inputs!B1:B4,Inputs!A1:A4)', 0, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.188.
test('The KURT function uses the supplied observations', () => {
  check('KURT(Inputs!A1:A4)', -1.2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.195.
test('The LINEST function uses the supplied observations', () => {
  check('INDEX(LINEST(Inputs!B1:B4,Inputs!A1:A4),1,1)', 2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.199.
test('The LOGEST function uses the supplied observations', () => {
  check('INDEX(LOGEST({2;4;8},Inputs!A1:A3),1,1)', 2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.247.
test('The PEARSON function uses the supplied observations', () => {
  check('PEARSON(Inputs!A1:A4,Inputs!B1:B4)', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.250.
test('The PERMUT function uses the supplied observations', () => {
  check('PERMUT(4,2)', 12);
});

// ECMA-376 Part 1, 18.17.7.260.
test('The PROB function uses the supplied observations', () => {
  check('PROB(Inputs!A1:A4,{0.25;0.25;0.25;0.25},2,3)', 0.5);
});

// ECMA-376 Part 1, 18.17.7.283.
test('The RSQ function uses the supplied observations', () => {
  check('RSQ(Inputs!A1:A4,Inputs!B1:B4)', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.292.
test('The SKEW function uses the supplied observations', () => {
  check('SKEW(Inputs!A1:A4)', 0, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.294.
test('The SLOPE function uses the supplied observations', () => {
  check('SLOPE(Inputs!B1:B4,Inputs!A1:A4)', 2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.298.
test('The STANDARDIZE function uses the supplied observations', () => {
  check('STANDARDIZE(5,3,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.300.
test('The STDEVA function uses the supplied observations', () => {
  check('STDEVA(Inputs!A1:A4)', Math.sqrt(5 / 3), 1e-14);
});

// ECMA-376 Part 1, 18.17.7.302.
test('The STDEVPA function uses the supplied observations', () => {
  check('STDEVPA(Inputs!A1:A4)', Math.sqrt(5 / 4), 1e-14);
});

// ECMA-376 Part 1, 18.17.7.303.
test('The STEYX function uses the supplied observations', () => {
  check('STEYX(Inputs!B1:B4,Inputs!A1:A4)', 0, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.328.
test('The TREND function uses the supplied observations', () => {
  check('INDEX(TREND(Inputs!B1:B4,Inputs!A1:A4,5),1,1)', 10, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.330.
test('The TRIMMEAN function uses the supplied observations', () => {
  check('TRIMMEAN(Inputs!A1:A4,0.5)', 2.5);
});

// ECMA-376 Part 1, 18.17.7.339.
test('The VARA function uses the supplied observations', () => {
  check('VARA(Inputs!A1:A4)', 5 / 3, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.341.
test('The VARPA function uses the supplied observations', () => {
  check('VARPA(Inputs!A1:A4)', 1.25);
});

// ECMA-376 Part 1, 18.17.7.63.
test('The COVAR function uses the supplied observations', () => {
  check('COVAR(Inputs!A1:A4,Inputs!B1:B4)', 2.5);
});

// ECMA-376 Part 1, 18.17.7.299.
test('The STDEV function uses the supplied observations', () => {
  check('STDEV(Inputs!A1:A4)', Math.sqrt(5 / 3), 1e-14);
});

// ECMA-376 Part 1, 18.17.7.301.
test('The STDEVP function uses the supplied observations', () => {
  check('STDEVP(Inputs!A1:A4)', Math.sqrt(5 / 4), 1e-14);
});

// ECMA-376 Part 1, 18.17.7.338.
test('The VAR function uses the supplied observations', () => {
  check('VAR(Inputs!A1:A4)', 5 / 3, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.340.
test('The VARP function uses the supplied observations', () => {
  check('VARP(Inputs!A1:A4)', 1.25, 1e-14);
});

test('The COVARIANCE.P function uses the supplied observations', () => {
  check('_xlfn.COVARIANCE.P(Inputs!A1:A4,Inputs!B1:B4)', 2.5, 5e-15);
});

test('The COVARIANCE.S function uses the supplied observations', () => {
  check('_xlfn.COVARIANCE.S(Inputs!A1:A4,Inputs!B1:B4)', 3.3333333333333335, 5e-15);
});

test('The FORECAST.LINEAR function uses the supplied observations', () => {
  check('_xlfn.FORECAST.LINEAR(6,Inputs!B1:B4,Inputs!A1:A4)', 12, 1e-14);
});

test('The STDEV.P function uses the supplied observations', () => {
  check('_xlfn.STDEV.P(Inputs!A1:A4)', 1.118033988749895, 2e-15);
});

test('The STDEV.S function uses the supplied observations', () => {
  check('_xlfn.STDEV.S(Inputs!A1:A4)', 1.2909944487358056, 2e-15);
});

test('The VAR.P function uses the supplied observations', () => {
  check('_xlfn.VAR.P(Inputs!A1:A4)', 1.25, 0);
});

test('The VAR.S function uses the supplied observations', () => {
  check('_xlfn.VAR.S(Inputs!A1:A4)', 1.6666666666666667, 1e-15);
});

test('The SKEW.P function uses the supplied observations', () => {
  check('_xlfn.SKEW.P(Inputs!A1:A4)', 0, 3e-15);
});
