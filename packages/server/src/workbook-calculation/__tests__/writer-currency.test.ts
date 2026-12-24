/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ECMA-376 Part 1, 18.17.2.4, 18.17.3 and 18.17.7.278.
// Check the saved x:v (ST_Xstring, 18.3.1.96) after each conversion.
import { test } from 'bun:test';
import { check, refuse } from './writer-functions';
test('The EUROCONVERT function converts at the fixed rate and rounds the result', () => {
  check('EUROCONVERT(1.2,"DEM","EUR")', 0.61);
});

test('The EUROCONVERT function rounds intermediate euros to three significant digits', () => {
  check('EUROCONVERT(1,"FRF","EUR",TRUE,3)', 0.152);
});

test('The EUROCONVERT function rounds the intermediate euros before rounding the final value', () => {
  check('EUROCONVERT(1,"FRF","EUR",FALSE,3)', 0.15);
});

test('The EUROCONVERT function applies the target rate to the rounded intermediate amount', () => {
  check('EUROCONVERT(1,"FRF","DEM",TRUE,3)', 0.29728616, undefined, 1e-15);
});

test('The EUROCONVERT function retains an unchanged negative amount including its fractional part', () => {
  check('EUROCONVERT(-1.235,"itl","ITL")', -1.235);
});

test('The EUROCONVERT function keeps a small intermediate exponent', () => {
  check('EUROCONVERT(0.01,"FRF","EUR",TRUE,3)', 0.00152);
});

test('The EUROCONVERT function keeps three digits in a large amount', () => {
  check('EUROCONVERT(16000,"FRF","EUR",TRUE,3)', 2440);
});

test('The EUROCONVERT function retains zero for zero input', () => {
  check('EUROCONVERT(0,"IEP","DEM",TRUE,3)', 0);
});

test('The EUROCONVERT function uses the full intermediate amount when the option is absent', () => {
  check('EUROCONVERT(123.45,"FRF","DEM")', 36.81);
});

test('The EUROCONVERT function keeps the full rate when the source is already euros', () => {
  check('EUROCONVERT(1,"EUR","PTE",TRUE,3)', 200.482);
});

test('The EUROCONVERT function accepts mixed case codes with an omitted fourth argument', () => {
  check('EUROCONVERT(1,"fRf","DEm",,3)', 0.3);
});

test('The EUROCONVERT function converts the value from a referenced cell', () => {
  check('EUROCONVERT(Inputs!B6,"EUR","ITL")', 11618);
});

test('The EUROCONVERT function uses an imported prefix and rounds a negative tie', () => {
  check('_xlfn.EUROCONVERT(-2,"EUR","GRD")', -682);
});

test('The EUROCONVERT function rejects an unrecognized code', () => {
  check('EUROCONVERT(1,"USD","EUR")', { kind: 'error', code: '#VALUE!' });
});

test('The EUROCONVERT function requires exact codes including length', () => {
  check('EUROCONVERT(1,"EUR","DEM ")', { kind: 'error', code: '#VALUE!' });
});

test('The EUROCONVERT function rejects an intermediate precision below three', () => {
  check('EUROCONVERT(1,"FRF","EUR",TRUE,2)', { kind: 'error', code: '#VALUE!' });
});

test('The EUROCONVERT function requires an integral precision', () => {
  check('EUROCONVERT(1,"FRF","EUR",TRUE,3.5)', { kind: 'error', code: '#VALUE!' });
});

test('The EUROCONVERT function propagates the first cell error', () => {
  check('EUROCONVERT(1/0,"FRF",NA())', { kind: 'error', code: '#DIV/0!' });
});

test('The EUROCONVERT function rejects an overflow', () => {
  check('EUROCONVERT(1E307,"EUR","ITL")', { kind: 'error', code: '#NUM!' });
});

test('The EUROCONVERT function retains the full BEF rate', () => {
  check('EUROCONVERT(1,"EUR","BEF",TRUE)', 40.3399);
});

test('The EUROCONVERT function retains the full LUF rate', () => {
  check('EUROCONVERT(1,"EUR","LUF",TRUE)', 40.3399);
});

test('The EUROCONVERT function retains the full DEM rate', () => {
  check('EUROCONVERT(1,"EUR","DEM",TRUE)', 1.95583);
});

test('The EUROCONVERT function retains the full ESP rate', () => {
  check('EUROCONVERT(1,"EUR","ESP",TRUE)', 166.386);
});

test('The EUROCONVERT function retains the full FRF rate', () => {
  check('EUROCONVERT(1,"EUR","FRF",TRUE)', 6.55957);
});

test('The EUROCONVERT function retains the full IEP rate', () => {
  check('EUROCONVERT(1,"EUR","IEP",TRUE)', 0.787564);
});

test('The EUROCONVERT function retains the full ITL rate', () => {
  check('EUROCONVERT(1,"EUR","ITL",TRUE)', 1936.27);
});

test('The EUROCONVERT function retains the full NLG rate', () => {
  check('EUROCONVERT(1,"EUR","NLG",TRUE)', 2.20371);
});

test('The EUROCONVERT function retains the full ATS rate', () => {
  check('EUROCONVERT(1,"EUR","ATS",TRUE)', 13.7603);
});

test('The EUROCONVERT function retains the full PTE rate', () => {
  check('EUROCONVERT(1,"EUR","PTE",TRUE)', 200.482);
});

test('The EUROCONVERT function retains the full FIM rate', () => {
  check('EUROCONVERT(1,"EUR","FIM",TRUE)', 5.94573);
});

test('The EUROCONVERT function retains the full GRD rate', () => {
  check('EUROCONVERT(1,"EUR","GRD",TRUE)', 340.75);
});

test('The EUROCONVERT function retains the full SIT rate', () => {
  check('EUROCONVERT(1,"EUR","SIT",TRUE)', 239.64);
});
test('a multi-cell conversion has no scalar destination', () => {
  refuse('EUROCONVERT(Inputs!A6:C6,"EUR","DEM")', 'function-not-calculated');
});
