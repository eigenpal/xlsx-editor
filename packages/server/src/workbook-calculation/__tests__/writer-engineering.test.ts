/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check as calculate, error, type Expected } from './writer-functions';
function check(formula: string, value: Expected, tolerance = 0) {
  calculate(formula, value, undefined, tolerance);
}

// ECMA-376 Part 1, 18.17.7.23.
test('The BESSELI function saves its result after manual calculation', () => {
  check('BESSELI(0,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.24.
test('The BESSELJ function saves its result after manual calculation', () => {
  check('BESSELJ(0,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.25.
test('The BESSELK function saves its result after manual calculation', () => {
  check('BESSELK(1,0)', 0.4210244382407083, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.26.
test('The BESSELY function saves its result after manual calculation', () => {
  check('BESSELY(1,0)', 0.08825696421567696, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function saves its result after manual calculation', () => {
  check('BIN2DEC("101")', 5);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function saves its result after manual calculation', () => {
  check('BIN2HEX("1010")', 'A');
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function saves its result after manual calculation', () => {
  check('BIN2OCT("1010")', '12');
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function saves its result after manual calculation', () => {
  check('COMPLEX(3,2)', '3+2i');
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function saves its result after manual calculation', () => {
  check('CONVERT(1,"m","cm")', 100);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function saves its result after manual calculation', () => {
  check('DEC2BIN(10)', '1010');
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function saves its result after manual calculation', () => {
  check('DEC2HEX(10)', 'A');
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function saves its result after manual calculation', () => {
  check('DEC2OCT(10)', '12');
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function saves its result after manual calculation', () => {
  check('DELTA(2,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function saves its result after manual calculation', () => {
  check('ERF(0)', 0);
});

// ECMA-376 Part 1, 18.17.7.109.
test('The ERFC function saves its result after manual calculation', () => {
  check('ERFC(0)', 1);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function saves its result after manual calculation', () => {
  check('GESTEP(3,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function saves its result after manual calculation', () => {
  check('HEX2BIN("A")', '1010');
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function saves its result after manual calculation', () => {
  check('HEX2DEC("A")', 10);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function saves its result after manual calculation', () => {
  check('HEX2OCT("A")', '12');
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function saves its result after manual calculation', () => {
  check('IMABS("3+4i")', 5);
});

// ECMA-376 Part 1, 18.17.7.150.
test('The IMAGINARY function saves its result after manual calculation', () => {
  check('IMAGINARY("3+4i")', 4);
});

// ECMA-376 Part 1, 18.17.7.151.
test('The IMARGUMENT function saves its result after manual calculation', () => {
  check('IMARGUMENT("1")', 0);
});

// ECMA-376 Part 1, 18.17.7.152.
test('The IMCONJUGATE function saves its result after manual calculation', () => {
  check('IMCONJUGATE("3+4i")', '3-4i');
});

// ECMA-376 Part 1, 18.17.7.153.
test('The IMCOS function saves its result after manual calculation', () => {
  check('IMCOS("0")', '1');
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function saves its result after manual calculation', () => {
  check('IMDIV("2+2i","2")', '1+i');
});

// ECMA-376 Part 1, 18.17.7.155.
test('The IMEXP function saves its result after manual calculation', () => {
  check('IMEXP("0")', '1');
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function saves its result after manual calculation', () => {
  check('IMLN("1")', '0');
});

// ECMA-376 Part 1, 18.17.7.157.
test('The IMLOG10 function saves its result after manual calculation', () => {
  check('IMLOG10("1")', '0');
});

// ECMA-376 Part 1, 18.17.7.158.
test('The IMLOG2 function saves its result after manual calculation', () => {
  check('IMLOG2("1")', '0');
});

// ECMA-376 Part 1, 18.17.7.159.
test('The IMPOWER function saves its result after manual calculation', () => {
  check('IMPOWER("2",3)', '8');
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function saves its result after manual calculation', () => {
  check('IMPRODUCT("2","3")', '6');
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function saves its result after manual calculation', () => {
  check('IMREAL("3+4i")', 3);
});

// ECMA-376 Part 1, 18.17.7.162.
test('The IMSIN function saves its result after manual calculation', () => {
  check('IMSIN("0")', '0');
});

// ECMA-376 Part 1, 18.17.7.163.
test('The IMSQRT function saves its result after manual calculation', () => {
  check('IMSQRT("4")', '2');
});

// ECMA-376 Part 1, 18.17.7.164.
test('The IMSUB function saves its result after manual calculation', () => {
  check('IMSUB("4","2")', '2');
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function saves its result after manual calculation', () => {
  check('IMSUM("3","2")', '5');
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function saves its result after manual calculation', () => {
  check('OCT2BIN("12")', '1010');
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function saves its result after manual calculation', () => {
  check('OCT2DEC("12")', 10);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function saves its result after manual calculation', () => {
  check('OCT2HEX("12")', 'A');
});

// ECMA-376 Part 1, 18.17.7.23.
test('The BESSELI function reports an out-of-domain argument', () => {
  check('BESSELI(1,-1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.24.
test('The BESSELJ function reports an out-of-domain argument', () => {
  check('BESSELJ(1,-1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.25.
test('The BESSELK function reports an out-of-domain argument', () => {
  check('BESSELK(1,-1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.26.
test('The BESSELY function reports an out-of-domain argument', () => {
  check('BESSELY(1,-1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function reports an out-of-domain argument', () => {
  check('BIN2DEC("102")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function reports an out-of-domain argument', () => {
  check('BIN2HEX("11111",1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function reports an out-of-domain argument', () => {
  check('BIN2OCT("1111",1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function reports an out-of-domain argument', () => {
  check('COMPLEX(1,2,"k")', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function reports an out-of-domain argument', () => {
  check('CONVERT(1,"m","s")', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function reports an out-of-domain argument', () => {
  check('DEC2BIN(512)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function reports an out-of-domain argument', () => {
  check('DEC2HEX(256,2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function reports an out-of-domain argument', () => {
  check('DEC2OCT(64,2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.159.
test('The IMPOWER function reports an out-of-domain argument', () => {
  check('IMPOWER("0",2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function reports an out-of-domain argument', () => {
  check('HEX2BIN("200")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function reports an out-of-domain argument', () => {
  check('HEX2DEC("XX")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function reports an out-of-domain argument', () => {
  check('HEX2OCT("40",2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function reports an out-of-domain argument', () => {
  check('OCT2BIN("1000")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function reports an out-of-domain argument', () => {
  check('OCT2DEC("8")', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function reports an out-of-domain argument', () => {
  check('OCT2HEX("100",1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function handles the stated endpoint', () => {
  check('DELTA(0)', 1);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function handles the stated endpoint', () => {
  check('ERF(0.5,0.5)', 0);
});

// ECMA-376 Part 1, 18.17.7.109.
test('The ERFC function handles the stated endpoint', () => {
  check('ERFC(1)', 0.15729920705028513, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function handles the stated endpoint', () => {
  check('GESTEP(3,3)', 1);
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function handles the stated endpoint', () => {
  check('IMABS("0")', 0);
});

// ECMA-376 Part 1, 18.17.7.150.
test('The IMAGINARY function handles the stated endpoint', () => {
  check('IMAGINARY("-i")', -1);
});

// ECMA-376 Part 1, 18.17.7.151.
test('The IMARGUMENT function handles the stated endpoint', () => {
  check('IMARGUMENT("i")', Math.PI / 2, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.152.
test('The IMCONJUGATE function handles the stated endpoint', () => {
  check('IMCONJUGATE("3-i")', '3+i');
});

// ECMA-376 Part 1, 18.17.7.153.
test('The IMCOS function handles the stated endpoint', () => {
  check('IMCOS("0i")', '1');
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function handles the stated endpoint', () => {
  check('IMDIV("0","1+i")', '0');
});

// ECMA-376 Part 1, 18.17.7.155.
test('The IMEXP function handles the stated endpoint', () => {
  check('IMEXP("0i")', '1');
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function handles the stated endpoint', () => {
  check('IMLN("1+0i")', '0');
});

// ECMA-376 Part 1, 18.17.7.157.
test('The IMLOG10 function handles the stated endpoint', () => {
  check('IMLOG10("1+0i")', '0');
});

// ECMA-376 Part 1, 18.17.7.158.
test('The IMLOG2 function handles the stated endpoint', () => {
  check('IMLOG2("1+0i")', '0');
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function handles the stated endpoint', () => {
  check('IMPRODUCT("1+i","1-i")', '2');
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function handles the stated endpoint', () => {
  check('IMREAL("i")', 0);
});

// ECMA-376 Part 1, 18.17.7.162.
test('The IMSIN function handles the stated endpoint', () => {
  check('IMSIN("0i")', '0');
});

// ECMA-376 Part 1, 18.17.7.163.
test('The IMSQRT function handles the stated endpoint', () => {
  check('IMSQRT("0")', '0');
});

// ECMA-376 Part 1, 18.17.7.164.
test('The IMSUB function handles the stated endpoint', () => {
  check('IMSUB("2+i","2+i")', '0');
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function handles the stated endpoint', () => {
  check('IMSUM("1-i","-1+i")', '0');
});
