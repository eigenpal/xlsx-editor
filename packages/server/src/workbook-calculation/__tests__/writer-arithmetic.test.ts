/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './writer-functions';

// ECMA-376 Part 1, 18.17.7.4.
test('ACOS(1) returns 0', () => {
  check('ACOS(1)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.5.
test('ACOSH(1) returns 0', () => {
  check('ACOSH(1)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.12.
test('ASIN(0) returns 0', () => {
  check('ASIN(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.13.
test('ASINH(0) returns 0', () => {
  check('ASINH(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.14.
test('ATAN(1) returns Math.PI/4', () => {
  check('ATAN(1)', Math.PI / 4, []);
});

// ECMA-376 Part 1, 18.17.7.15.
test('ATAN2(0,2) returns Math.PI/2', () => {
  check('ATAN2(0,2)', Math.PI / 2, []);
});

// ECMA-376 Part 1, 18.17.7.16.
test('ATANH(0) returns 0', () => {
  check('ATANH(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.50.
test('COS(0) returns 1', () => {
  check('COS(0)', 1, []);
});

// ECMA-376 Part 1, 18.17.7.51.
test('COSH(0) returns 1', () => {
  check('COSH(0)', 1, []);
});

// ECMA-376 Part 1, 18.17.7.87.
test('DEGREES(PI()) returns 180', () => {
  check('DEGREES(PI())', 180, []);
});

// ECMA-376 Part 1, 18.17.7.113.
test('EXP(0) returns 1', () => {
  check('EXP(0)', 1, []);
});

// ECMA-376 Part 1, 18.17.7.196.
test('LN(1) returns 0', () => {
  check('LN(1)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.197.
test('LOG(8,2) returns 3', () => {
  check('LOG(8,2)', 3, []);
});

// ECMA-376 Part 1, 18.17.7.198.
test('LOG10(100) returns 2', () => {
  check('LOG10(100)', 2, []);
});

// ECMA-376 Part 1, 18.17.7.252.
test('PI() returns Math.PI', () => {
  check('PI()', Math.PI, []);
});

// ECMA-376 Part 1, 18.17.7.255.
test('POWER(5,3) returns 125', () => {
  check('POWER(5,3)', 125, []);
});

// ECMA-376 Part 1, 18.17.7.266.
test('RADIANS(180) returns Math.PI', () => {
  check('RADIANS(180)', Math.PI, []);
});

// ECMA-376 Part 1, 18.17.7.289.
test('SIGN(-7) returns -1', () => {
  check('SIGN(-7)', -1, []);
});

// ECMA-376 Part 1, 18.17.7.290.
test('SIN(0) returns 0', () => {
  check('SIN(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.291.
test('SINH(0) returns 0', () => {
  check('SINH(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.296.
test('SQRT(81) returns 9', () => {
  check('SQRT(81)', 9, []);
});

// ECMA-376 Part 1, 18.17.7.297.
test('SQRTPI(0) returns 0', () => {
  check('SQRTPI(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.316.
test('TAN(0) returns 0', () => {
  check('TAN(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.317.
test('TANH(0) returns 0', () => {
  check('TANH(0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(7,2) returns 8', () => {
  check('CEILING(7,2)', 8, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(-7,-2) returns -8', () => {
  check('ECMA.CEILING(-7,-2)', -8, []);
});

// ECMA-376 Part 1, 18.17.7.111.
test('EVEN(3) returns 4', () => {
  check('EVEN(3)', 4, []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(7,2) returns 6', () => {
  check('FLOOR(7,2)', 6, []);
});

// ECMA-376 Part 1, 18.17.7.169.
test('INT(-1.5) returns -2', () => {
  check('INT(-1.5)', -2, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(-5,2) returns -4', () => {
  check('ISO.CEILING(-5,2)', -4, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(11,4) returns 3', () => {
  check('MOD(11,4)', 3, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(8,3) returns 9', () => {
  check('MROUND(8,3)', 9, []);
});

// ECMA-376 Part 1, 18.17.7.240.
test('ODD(4) returns 5', () => {
  check('ODD(4)', 5, []);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT(-7,3) returns -2', () => {
  check('QUOTIENT(-7,3)', -2, []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN(5.37,1) returns 5.3', () => {
  check('ROUNDDOWN(5.37,1)', 5.3, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP(5.31,1) returns 5.4', () => {
  check('ROUNDUP(5.31,1)', 5.4, []);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC(-54.4,0) returns -54', () => {
  check('TRUNC(-54.4,0)', -54, []);
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN(5,2) returns 10', () => {
  check('COMBIN(5,2)', 10, []);
});

// ECMA-376 Part 1, 18.17.7.115.
test('FACT(5) returns 120', () => {
  check('FACT(5)', 120, []);
});

// ECMA-376 Part 1, 18.17.7.116.
test('FACTDOUBLE(7) returns 105', () => {
  check('FACTDOUBLE(7)', 105, []);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD(15,30) returns 15', () => {
  check('GCD(15,30)', 15, []);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM(6,8) returns 24', () => {
  check('LCM(6,8)', 24, []);
});

// ECMA-376 Part 1, 18.17.7.222.
test('MULTINOMIAL(2,3) returns 10', () => {
  check('MULTINOMIAL(2,3)', 10, []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(49) returns XLIX', () => {
  check('ROMAN(49)', 'XLIX', []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2,0,1,{1,2,3}) returns 17', () => {
  check('SERIESSUM(2,0,1,{1,2,3})', 17, []);
});
