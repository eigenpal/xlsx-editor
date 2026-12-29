/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check as calculate, refuse, error, type Expected } from './writer-functions';
function check(formula: string, value: Expected, tolerance = 0) {
  calculate(formula, value, undefined, tolerance, { decimal: '.' });
}

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function retains a small pair followed by a large pair', () => {
  check('IMPRODUCT("1E-200","1E-200","1E200","1E200")', '1');
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function retains a large pair followed by a small pair', () => {
  check('IMPRODUCT("1E200","1E200","1E-200","1E-200")', '1');
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function rescales both coefficients and keeps the first suffix', () => {
  check('IMPRODUCT("1E200+1E200j","1E200-1E200i","1E-200j","1E-200")', '2j');
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function retains an exact zero after a large partial product', () => {
  check('IMPRODUCT("1E300","1E300","0")', '0');
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function does not overflow before cancellation', () => {
  check('IMSUM("1E308","1E308","-1E308","-1E308")', '0');
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function preserves a small real and imaginary remainder', () => {
  check('IMSUM("1E308+1E308j","1-2j","-1E308-1E308j")', '1-2j');
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function reports true overflow', () => {
  check('IMSUM("1E308","1E308")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function keeps a finite logarithm of a large magnitude', () => {
  check('IMREAL(IMLN("1.5E308+1.5E308j"))', 709.948247340554, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.158.
test('The IMLOG2 function keeps a finite logarithm of a large magnitude', () => {
  check('IMREAL(IMLOG2("1.5E308+1.5E308j"))', Math.log2(1.5e308) + 0.5, 1e-11);
});

// ECMA-376 Part 1, 18.17.7.157.
test('The IMLOG10 function keeps a finite logarithm of a large magnitude', () => {
  check('IMREAL(IMLOG10("1.5E308+1.5E308j"))', Math.log10(1.5e308) + Math.log10(2) / 2, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function preserves a tiny increment near unit magnitude', () => {
  check('IMREAL(IMLN("1+1E-10i"))', 5e-21, 1e-35);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function retains the ratio when both squared magnitudes overflow', () => {
  check('IMDIV("1E308+1E308j","1E308+1E308j")', '1');
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function retains the quotient of subnormal products', () => {
  check('IMDIV("1E-300+1E-300i","1E-300-1E-300i")', 'i');
});

// ECMA-376 Part 1, 18.17.7.159.
test('The IMPOWER function handles a finite reciprocal of a large magnitude', () => {
  check('IMREAL(IMPOWER("1.5E308+1.5E308j",-1))', 1 / 1.5e308 / 2, 1e-322);
});

// ECMA-376 Part 1, 18.17.5.4 and 18.17.7.306. The sum itself is #NUM!.
test('The PERCENTOF function keeps the stored value when a sum passes the double range', () => {
  check('SUM({1E308,1E308})', error('#NUM!'));
  for (const args of ['{1E308,1E308},{1E308,1E308}', '1,{1E308,1E308}', '{1E308,1E308},1'])
    refuse('_xlfn.PERCENTOF(' + args + ')', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.306.
test('The PERCENTOF function rounds after each addition, as SUM does', () => {
  check('SUM({1E20,2,-1E20})/SUM({8})', 0);
  check('_xlfn.PERCENTOF({1E20,2,-1E20},{8})', 0);
  check('_xlfn.PERCENTOF({1E20,-1E20,2},{8})', 0.25);
});

// ECMA-376 Part 1, 18.17.7.306.
test('The PERCENTOF function rounds a halfway sum before division, as SUM does', () => {
  check('SUM({9007199254740992,1})/SUM({3})', 3002399751580330.5);
  check('_xlfn.PERCENTOF({9007199254740992,1},{3})', 3002399751580330.5);
});

test('The CEILING.MATH function calculates a multiple with overflowing division', () => {
  check('_xlfn.CEILING.MATH(1E300,1E-300)', 1e300);
});

test('The CEILING.MATH function calculates a multiple with underflowing division', () => {
  check('_xlfn.CEILING.MATH(-1E-300,1E300)', 0);
});

test('The CEILING.MATH function calculates a multiple with large integral division', () => {
  check('_xlfn.CEILING.MATH(9007199254740989,2)', 9007199254740990);
});

test('The CEILING.PRECISE function calculates a multiple with overflowing division', () => {
  check('_xlfn.CEILING.PRECISE(1E300,1E-300)', 1e300);
});

test('The CEILING.PRECISE function calculates a multiple with underflowing division', () => {
  check('_xlfn.CEILING.PRECISE(-1E-300,1E300)', 0);
});

test('The CEILING.PRECISE function calculates a multiple with large integral division', () => {
  check('_xlfn.CEILING.PRECISE(9007199254740989,2)', 9007199254740990);
});

test('The FLOOR.MATH function calculates a multiple with overflowing division', () => {
  check('_xlfn.FLOOR.MATH(1E300,1E-300)', 1e300);
});

test('The FLOOR.MATH function calculates a multiple with underflowing division', () => {
  check('_xlfn.FLOOR.MATH(-1E-300,1E300)', -1e300);
});

test('The FLOOR.MATH function calculates a multiple with large integral division', () => {
  check('_xlfn.FLOOR.MATH(9007199254740989,2)', 9007199254740988);
});

test('The FLOOR.PRECISE function calculates a multiple with overflowing division', () => {
  check('_xlfn.FLOOR.PRECISE(1E300,1E-300)', 1e300);
});

test('The FLOOR.PRECISE function calculates a multiple with underflowing division', () => {
  check('_xlfn.FLOOR.PRECISE(-1E-300,1E300)', -1e300);
});

test('The FLOOR.PRECISE function calculates a multiple with large integral division', () => {
  check('_xlfn.FLOOR.PRECISE(9007199254740989,2)', 9007199254740988);
});

// ECMA-376 Part 1, 18.17.7.161.
test('A comma convention does not authorize period decimals', () => {
  refuse('IMREAL("0.25+2i")', 'text-conversion', undefined, { decimal: ',' });
});
