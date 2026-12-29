/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.49.
test('The CORREL function retains the sign of large products', () => {
  check('CORREL({1E80,-1E80},{1E80,-1E80})', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.247.
test('The PEARSON function retains the sign of large products', () => {
  check('PEARSON({1E80,-1E80},{-1E80,1E80})', -1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.283.
test('The RSQ function retains the sign of large products', () => {
  check('RSQ({1E80,-1E80},{-1E80,1E80})', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.294.
test('The SLOPE function preserves a midpoint between neighboring large predictors', () => {
  check('SLOPE({0,1},{9007199254740992,9007199254740994})', 0.5, 0);
});

// ECMA-376 Part 1, 18.17.7.126.
test('The FORECAST function preserves a midpoint between neighboring large predictors', () => {
  check('FORECAST(9007199254740996,{0,1},{9007199254740992,9007199254740994})', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.195.
test('The LINEST function preserves a midpoint between neighboring large predictors', () => {
  check('INDEX(LINEST({0,1},{9007199254740992,9007199254740994}),1,1)', 0.5, 0);
});

// ECMA-376 Part 1, 18.17.7.328.
test('The TREND function preserves a midpoint between neighboring large predictors', () => {
  check('INDEX(TREND({0,1},{9007199254740992,9007199254740994},9007199254740996),1,1)', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.338.
test('The VAR function centers adjacent large observations exactly', () => {
  check('VAR({9007199254740992,9007199254740994})', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.340.
test('The VARP function centers adjacent large observations exactly', () => {
  check('VARP({9007199254740992,9007199254740994})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.339.
test('The VARA function centers adjacent large observations exactly', () => {
  check('VARA({9007199254740992,9007199254740994})', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.341.
test('The VARPA function centers adjacent large observations exactly', () => {
  check('VARPA({9007199254740992,9007199254740994})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.299.
test('The STDEV function centers adjacent large observations exactly', () => {
  check('STDEV({9007199254740992,9007199254740994})', Math.SQRT2, 0);
});

// ECMA-376 Part 1, 18.17.7.301.
test('The STDEVP function centers adjacent large observations exactly', () => {
  check('STDEVP({9007199254740992,9007199254740994})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.300.
test('The STDEVA function centers adjacent large observations exactly', () => {
  check('STDEVA({9007199254740992,9007199254740994})', Math.SQRT2, 0);
});

// ECMA-376 Part 1, 18.17.7.302.
test('The STDEVPA function centers adjacent large observations exactly', () => {
  check('STDEVPA({9007199254740992,9007199254740994})', 1, 0);
});

test('The STDEV.P function centers adjacent large observations exactly', () => {
  check('_xlfn.STDEV.P({9007199254740992,9007199254740994})', 1, 0);
});

test('The STDEV.S function centers adjacent large observations exactly', () => {
  check('_xlfn.STDEV.S({9007199254740992,9007199254740994})', Math.SQRT2, 0);
});

test('The VAR.S function centers adjacent large observations exactly', () => {
  check('_xlfn.VAR.S({9007199254740992,9007199254740994})', 2, 0);
});

test('The VAR.P function centers adjacent large observations exactly', () => {
  check('_xlfn.VAR.P({9007199254740992,9007199254740994})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.17.
test('The AVEDEV function centers adjacent large observations exactly', () => {
  check('AVEDEV({9007199254740992,9007199254740994})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.89.
test('The DEVSQ function centers adjacent large observations exactly', () => {
  check('DEVSQ({9007199254740992,9007199254740994})', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.63.
test('The COVAR function centers two adjacent large observations exactly', () => {
  check('COVAR({9007199254740992,9007199254740994},{9007199254740992,9007199254740994})', 1, 0);
});

test('The COVARIANCE.P function centers two adjacent large observations exactly', () => {
  check(
    '_xlfn.COVARIANCE.P({9007199254740992,9007199254740994},{9007199254740992,9007199254740994})',
    1,
    0
  );
});

test('The COVARIANCE.S function centers two adjacent large observations exactly', () => {
  check(
    '_xlfn.COVARIANCE.S({9007199254740992,9007199254740994},{9007199254740992,9007199254740994})',
    2,
    0
  );
});

test('The FORECAST.LINEAR function preserves a midpoint between adjacent observations', () => {
  check('_xlfn.FORECAST.LINEAR(9007199254740996,{0,1},{9007199254740992,9007199254740994})', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.298.
test('The STANDARDIZE function scales an unrepresentable difference', () => {
  check('STANDARDIZE(1E308,-1E308,1E308)', 2, 0);
});

// ECMA-376 Part 1, 18.17.7.303.
test('The STEYX function has zero error for an exact line on a large axis', () => {
  check('STEYX({1,2,3},{1E308,0,-1E308})', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.188.
test('The KURT function normalizes fourth powers before rounding', () => {
  check('KURT({-1E90,0,0,1E90})', 1.5, 0);
});

// ECMA-376 Part 1, 18.17.7.292.
test('The SKEW function normalizes third powers before rounding', () => {
  check('SKEW({-1E200,0,1E200})', 0, 0);
});

test('The SKEW.P function normalizes third powers before rounding', () => {
  check('_xlfn.SKEW.P({-1E200,0,1E200})', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.139.
test('The HARMEAN function returns small nonzero values without overflowing a reciprocal', () => {
  check('HARMEAN(1E-310,3E-310)', 1.5e-310, 5e-324);
});

// ECMA-376 Part 1, 18.17.7.139.
test('The HARMEAN function retains a pair of equal large values', () => {
  check('HARMEAN(1E308,1E308)', 1e308, 0);
});

// ECMA-376 Part 1, 18.17.7.135.
test('The GEOMEAN function keeps precision when an early product is subnormal', () => {
  check('GEOMEAN(1E-200,3E-124,1E300)', 1.4422495703074084e-8, 1e-21);
});

// ECMA-376 Part 1, 18.17.7.135.
test('The GEOMEAN function retains equal values near the upper limit', () => {
  check('GEOMEAN(1E308,1E308)', 1e308, 0);
});

// ECMA-376 Part 1, 18.17.7.330.
test('The TRIMMEAN function keeps a small term between opposite large terms', () => {
  check('TRIMMEAN({-1E90,3,1E90},0)', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.17.
test('The AVEDEV function preserves distances below a midpoint rounded to the smaller endpoint', () => {
  check('AVEDEV({9007199254740992,9007199254740994,9007199254740994})', 8 / 9, 0);
});

// ECMA-376 Part 1, 18.17.7.195.
test('The LINEST function fits a line through the origin with very small observations', () => {
  check('INDEX(LINEST({1E-200,2E-200},{2E-200,4E-200},FALSE),1,1)', 0.5, 0);
});

// ECMA-376 Part 1, 18.17.7.292.
test('The SKEW function uses the sign of a nonzero third moment after cancellation', () => {
  check('SKEW({-1E150,-1E150,1E150})', Math.sqrt(3), 0);
});

test('The SKEW.P function uses all three observations to compute the population moment', () => {
  check('_xlfn.SKEW.P({-1E150,-1E150,1E150})', Math.SQRT1_2, 0);
});

// ECMA-376 Part 1, 18.17.7.49.
test('The CORREL function recalculates unchanged correlation after a large edit', () => {
  check('CORREL(Inputs!A1:A2,Inputs!A1:A2)', 1, 0, { ref: 'A1', value: 1e80, after: 1 });
});
