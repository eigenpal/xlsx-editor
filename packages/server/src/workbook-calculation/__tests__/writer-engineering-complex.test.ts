/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, refuse } from './writer-functions';
import { data, regional } from './engineering-inputs';

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function saves the selected suffix with fractional coefficients', () => {
  check('COMPLEX(Inputs!K1,Inputs!C3,"j")', '0.5-0.125j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function chooses i without a suffix', () => {
  check('COMPLEX(Inputs!A1,Inputs!B1)', '3+4i', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function defaults to i for an empty suffix slot', () => {
  check('COMPLEX(Inputs!A1,Inputs!B1,)', '3+4i', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function rejects a referenced blank as the suffix', () => {
  check('COMPLEX(Inputs!A1,Inputs!B1,Inputs!U1)', error('#VALUE!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function converts a logical coefficient and signed digits', () => {
  check('COMPLEX(Inputs!F1,Inputs!D2,"j")', '1-12j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function saves the magnitude of a conjugate', () => {
  check('IMABS(Inputs!G2)', 5, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.150.
test('The IMAGINARY function saves an implicit negative unit coefficient', () => {
  check('IMAGINARY(Inputs!G3)', -1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.151.
test('The IMARGUMENT function saves a negative quarter turn on the imaginary axis', () => {
  check('IMARGUMENT(Inputs!G3)', -Math.PI / 2, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.152.
test('The IMCONJUGATE function preserves the alternate imaginary suffix', () => {
  check('IMCONJUGATE(Inputs!G2)', '3+4j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function divides a complex value by the negative imaginary unit', () => {
  check('IMDIV(Inputs!G1,Inputs!G3)', '-4+3j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.155.
test('The IMEXP function saves the exponential of a real text coefficient', () => {
  check('IMEXP(Inputs!M1)', '7.38905609893065', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function saves the real logarithm of two as text', () => {
  check('IMLN(Inputs!M1)', '0.693147180559945', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.157.
test('The IMLOG10 function saves a negative logarithm as text', () => {
  check('IMLOG10("0.01")', '-2', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.158.
test('The IMLOG2 function saves the binary order of a fractional power', () => {
  check('IMLOG2("0.125")', '-3', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.159.
test('The IMPOWER function saves the reciprocal of a real square', () => {
  check('IMPOWER(Inputs!M1,Inputs!C2)', '0.25', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function saves the exact product of a conjugate pair', () => {
  check('IMPRODUCT(Inputs!G1:G2)', '25', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function saves a negative decimal coefficient', () => {
  check('IMREAL("-0.125+7j")', -0.125, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.163.
test('The IMSQRT function preserves the suffix on a root with two nonzero components', () => {
  check('IMSQRT(Inputs!G2)', '2-j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.164.
test('The IMSUB function saves the difference of conjugate values', () => {
  check('IMSUB(Inputs!G1,Inputs!G2)', '8j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function saves the range sum including a negative unit', () => {
  check('IMSUM(Inputs!G1:G3)', '6-j', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.162.
test('The IMSIN function saves the real axis value with a text result', () => {
  check('IMSIN(Inputs!M1)', '0.909297426825682', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.162.
test('The IMSIN function propagates a referenced input error', () => {
  check('IMSIN(Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.153.
test('The IMCOS function saves the real axis value with a text result', () => {
  check('IMCOS(Inputs!M1)', '-0.416146836547142', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.153.
test('The IMCOS function propagates a referenced input error', () => {
  check('IMCOS(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMCOSH function saves the real axis value with a text result', () => {
  check('_xlfn.IMCOSH(Inputs!M1)', '3.76219569108363', data, 0, regional);
});

test('The IMCOSH function propagates a referenced input error', () => {
  check('_xlfn.IMCOSH(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMCOT function saves the real axis value with a text result', () => {
  check('_xlfn.IMCOT(Inputs!M1)', '-0.457657554360286', data, 0, regional);
});

test('The IMCOT function propagates a referenced input error', () => {
  check('_xlfn.IMCOT(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMCSC function saves the real axis value with a text result', () => {
  check('_xlfn.IMCSC(Inputs!M1)', '1.09975017029462', data, 0, regional);
});

test('The IMCSC function propagates a referenced input error', () => {
  check('_xlfn.IMCSC(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMCSCH function saves the real axis value with a text result', () => {
  check('_xlfn.IMCSCH(Inputs!M1)', '0.275720564771783', data, 0, regional);
});

test('The IMCSCH function propagates a referenced input error', () => {
  check('_xlfn.IMCSCH(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMSEC function saves the real axis value with a text result', () => {
  check('_xlfn.IMSEC(Inputs!M1)', '-2.40299796172238', data, 0, regional);
});

test('The IMSEC function propagates a referenced input error', () => {
  check('_xlfn.IMSEC(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMSECH function saves the real axis value with a text result', () => {
  check('_xlfn.IMSECH(Inputs!M1)', '0.26580222883408', data, 0, regional);
});

test('The IMSECH function propagates a referenced input error', () => {
  check('_xlfn.IMSECH(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMSINH function saves the real axis value with a text result', () => {
  check('_xlfn.IMSINH(Inputs!M1)', '3.62686040784702', data, 0, regional);
});

test('The IMSINH function propagates a referenced input error', () => {
  check('_xlfn.IMSINH(Inputs!U4)', error('#N/A'), data, 0, regional);
});

test('The IMTAN function saves the real axis value with a text result', () => {
  check('_xlfn.IMTAN(Inputs!M1)', '-2.18503986326152', data, 0, regional);
});

test('The IMTAN function propagates a referenced input error', () => {
  check('_xlfn.IMTAN(Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function multiplies two imaginary units in an array', () => {
  check('IMPRODUCT({"j","-j"})', '1', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function adds a range to a separate coefficient', () => {
  check('IMSUM(Inputs!G1:G2,Inputs!M1)', '8', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function intersects a complex column at the result row', () => {
  check('IMABS(Inputs!G1:G3)', 5, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function selects the first member of a numerator array', () => {
  check('IMDIV({"6-8j","3"},Inputs!G2)', '2', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function rejects an explicit zero divisor', () => {
  check('IMDIV(Inputs!G1,Inputs!M3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function prioritizes the right error over invalid left text', () => {
  check('IMDIV(Inputs!D3,Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.160.
test('The IMPRODUCT function stops at malformed text before a later cell error', () => {
  check('IMPRODUCT(Inputs!D3,Inputs!U4)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.165.
test('The IMSUM function stops at the first stored error in row order', () => {
  check('IMSUM(Inputs!U3:U4,Inputs!D3)', error('#DIV/0!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function rejects a malformed coefficient from a text cell', () => {
  check('IMABS(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.150.
test('The IMAGINARY function rejects a malformed coefficient from a text cell', () => {
  check('IMAGINARY(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.151.
test('The IMARGUMENT function rejects a malformed coefficient from a text cell', () => {
  check('IMARGUMENT(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.152.
test('The IMCONJUGATE function rejects a malformed coefficient from a text cell', () => {
  check('IMCONJUGATE(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.155.
test('The IMEXP function rejects a malformed coefficient from a text cell', () => {
  check('IMEXP(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.156.
test('The IMLN function rejects a malformed coefficient from a text cell', () => {
  check('IMLN(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.157.
test('The IMLOG10 function rejects a malformed coefficient from a text cell', () => {
  check('IMLOG10(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.158.
test('The IMLOG2 function rejects a malformed coefficient from a text cell', () => {
  check('IMLOG2(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function rejects a malformed coefficient from a text cell', () => {
  check('IMREAL(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.163.
test('The IMSQRT function rejects a malformed coefficient from a text cell', () => {
  check('IMSQRT(Inputs!D3)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.164.
test('The IMSUB function keeps the first of two errors', () => {
  check('IMSUB(Inputs!U3,Inputs!U4)', error('#DIV/0!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function cancels scale when the denominator square overflows', () => {
  check('IMDIV("1E200+1E200j","1E200+1E200j")', '1', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.154.
test('The IMDIV function cancels scale when the denominator square underflows', () => {
  check('IMDIV("1E-200+1E-200j","1E-200+1E-200j")', '1', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.149.
test('The IMABS function uses both components when their squares overflow', () => {
  check('IMABS("3E200+4E200j")', 5e200, data, 1e185, regional);
});

// ECMA-376 Part 1, 18.17.7.150.
test('The IMAGINARY function uses a numeric cell as a purely real coefficient', () => {
  check('IMAGINARY(Inputs!B1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function accepts a numeric cell as a real value', () => {
  check('IMREAL(Inputs!C2)', -2, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.161.
test('The IMREAL function requires a decimal coefficient profile for a fraction', () => {
  refuse('IMREAL("0.125+2j")', 'text-conversion', data);
});

// ECMA-376 Part 1, 18.17.7.45.
test('The COMPLEX function refuses to infer decimal spelling from the host', () => {
  refuse('COMPLEX(Inputs!K1,Inputs!B1)', 'text-conversion', data);
});

// ECMA-376 Part 1, 18.17.7.149, 18.17.7.160, 18.17.7.164 and 18.17.7.165. No subclause says
// whether a blank is zero, is ignored or is ill-formed, so the workbook keeps its stored result.
test('A blank complex number keeps the stored result', () => {
  for (const formula of [
    'IMABS(Inputs!U1)',
    'IMSUB(Inputs!U1,Inputs!G1)',
    'IMSUM(Inputs!U1,Inputs!G1)',
    'IMPRODUCT(Inputs!G1,Inputs!U1)',
    'IMSUM(Inputs!G1:G4)',
  ])
    refuse(formula, 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.151.
test('The IMARGUMENT function refuses zero, which has no angle', () => {
  refuse('IMARGUMENT("0")', 'function-not-calculated', data, regional);
});

test('The complex reciprocal functions refuse their pole at zero', () => {
  for (const name of ['IMCOT', 'IMCSC', 'IMCSCH'])
    refuse(`_xlfn.${name}("0")`, 'function-not-calculated', data, regional);
});
