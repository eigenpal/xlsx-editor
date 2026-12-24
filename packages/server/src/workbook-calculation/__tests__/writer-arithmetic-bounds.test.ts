/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check, error, refuse, row } from './writer-functions';

/** Two-decimal amounts and logical forms in cells, as a workbook stores them. */
const amounts = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 0.35), c('B1', 0.01), c('C1', true)]) +
      row(2, [c('A2', -0.357), c('B2', -0.01), c('C2', false)]) +
      row(3, [c('A3', 4.35), c('B3', 100)]),
  },
];

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740991,3) returns 1', () => {
  check('MOD(9007199254740991,3)', 1, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740991,-3) returns -2', () => {
  check('MOD(9007199254740991,-3)', -2, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740991,11) returns 7', () => {
  check('MOD(9007199254740991,11)', 7, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740991,-11) returns -4', () => {
  check('MOD(9007199254740991,-11)', -4, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740991,3) returns 2', () => {
  check('MOD(-9007199254740991,3)', 2, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740991,-3) returns -1', () => {
  check('MOD(-9007199254740991,-3)', -1, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740991,11) returns 4', () => {
  check('MOD(-9007199254740991,11)', 4, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740991,-11) returns -7', () => {
  check('MOD(-9007199254740991,-11)', -7, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740990,3) returns 0', () => {
  check('MOD(9007199254740990,3)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740990,-3) returns 0', () => {
  check('MOD(9007199254740990,-3)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740990,11) returns 6', () => {
  check('MOD(9007199254740990,11)', 6, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9007199254740990,-11) returns -5', () => {
  check('MOD(9007199254740990,-11)', -5, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740990,3) returns 0', () => {
  check('MOD(-9007199254740990,3)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740990,-3) returns 0', () => {
  check('MOD(-9007199254740990,-3)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740990,11) returns 5', () => {
  check('MOD(-9007199254740990,11)', 5, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-9007199254740990,-11) returns -6', () => {
  check('MOD(-9007199254740990,-11)', -6, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING((10000000000000*10+1),10) returns 100000000000010', () => {
  check('ISO.CEILING((10000000000000*10+1),10)', 100000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING((10000000000000*10+1),10) returns 100000000000010', () => {
  check('ECMA.CEILING((10000000000000*10+1),10)', 100000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP((10000000000000*10+1),-1) returns 100000000000010', () => {
  check('ROUNDUP((10000000000000*10+1),-1)', 100000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN((10000000000000*10+1),-1) returns 100000000000000', () => {
  check('ROUNDDOWN((10000000000000*10+1),-1)', 100000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND((10000000000000*10+1),10) returns 100000000000000', () => {
  check('MROUND((10000000000000*10+1),10)', 100000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING((100000000000000*10+1),10) returns 1000000000000010', () => {
  check('ISO.CEILING((100000000000000*10+1),10)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING((100000000000000*10+1),10) returns 1000000000000010', () => {
  check('ECMA.CEILING((100000000000000*10+1),10)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP((100000000000000*10+1),-1) returns 1000000000000010', () => {
  check('ROUNDUP((100000000000000*10+1),-1)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN((100000000000000*10+1),-1) returns 1000000000000000', () => {
  check('ROUNDDOWN((100000000000000*10+1),-1)', 1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND((100000000000000*10+1),10) returns 1000000000000000', () => {
  check('MROUND((100000000000000*10+1),10)', 1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING((100000000000000*10+9),10) returns 1000000000000010', () => {
  check('ISO.CEILING((100000000000000*10+9),10)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING((100000000000000*10+9),10) returns 1000000000000010', () => {
  check('ECMA.CEILING((100000000000000*10+9),10)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP((100000000000000*10+9),-1) returns 1000000000000010', () => {
  check('ROUNDUP((100000000000000*10+9),-1)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN((100000000000000*10+9),-1) returns 1000000000000000', () => {
  check('ROUNDDOWN((100000000000000*10+9),-1)', 1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND((100000000000000*10+9),10) returns 1000000000000010', () => {
  check('MROUND((100000000000000*10+9),10)', 1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(1E-50,1E50) returns 1e+50', () => {
  check('ISO.CEILING(1E-50,1E50)', 1e50, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(1E50,1E-50) returns 1e+50', () => {
  check('ISO.CEILING(1E50,1E-50)', 1e50, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(1E-200,1E200) returns 1e+200', () => {
  check('ISO.CEILING(1E-200,1E200)', 1e200, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(1E200,1E-200) returns 1e+200', () => {
  check('ISO.CEILING(1E200,1E-200)', 1e200, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(1E-50,1E50) returns 1e+50', () => {
  check('ECMA.CEILING(1E-50,1E50)', 1e50, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(1E50,1E-50) returns 1e+50', () => {
  check('ECMA.CEILING(1E50,1E-50)', 1e50, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(1E-200,1E200) returns 1e+200', () => {
  check('ECMA.CEILING(1E-200,1E200)', 1e200, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(1E200,1E-200) returns 1e+200', () => {
  check('ECMA.CEILING(1E200,1E-200)', 1e200, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(1E-50,1E50) returns 0', () => {
  check('MROUND(1E-50,1E50)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(1E50,1E-50) returns 1e+50', () => {
  check('MROUND(1E50,1E-50)', 1e50, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(1E-200,1E200) returns 0', () => {
  check('MROUND(1E-200,1E200)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(1E200,1E-200) returns 1e+200', () => {
  check('MROUND(1E200,1E-200)', 1e200, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2^50,-2,1,{1125899906842624}) returns 8.881784197001252e-16', () => {
  check('SERIESSUM(2^50,-2,1,{1125899906842624})', 8.881784197001252e-16, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2^(-50),-2,1,{8.881784197001252e-16}) returns 1125899906842624', () => {
  check('SERIESSUM(2^(-50),-2,1,{8.881784197001252e-16})', 1125899906842624, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2^600,-2,1,{4.149515568880993e+180}) returns 2.409919865102884e-181', () => {
  check('SERIESSUM(2^600,-2,1,{4.149515568880993e+180})', 2.409919865102884e-181, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2^(-600),-2,1,{2.409919865102884e-181}) returns 4.149515568880993e+180', () => {
  check('SERIESSUM(2^(-600),-2,1,{2.409919865102884e-181})', 4.149515568880993e180, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(-(2^600),-3,1,{8.452712498170644e270}) returns -(2**-900)', () => {
  check('SERIESSUM(-(2^600),-3,1,{8.452712498170644e270})', -(2 ** -900), []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(-(2^(-600)),-3,1,{1.1830521861667747e-271}) returns -(2**900)', () => {
  check('SERIESSUM(-(2^(-600)),-3,1,{1.1830521861667747e-271})', -(2 ** 900), []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(2,2400,1,{0}) returns 0', () => {
  check('SERIESSUM(2,2400,1,{0})', 0, []);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM(-2,0.5,1,{0}) returns error(#NUM!)', () => {
  check('SERIESSUM(-2,0.5,1,{0})', error('#NUM!'), []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(-1E-200,1E200) returns 0', () => {
  check('CEILING(-1E-200,1E200)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(-1E-200,-1E200) returns -1e200', () => {
  check('CEILING(-1E-200,-1E200)', -1e200, []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(-1E-200,-1E200) returns 0', () => {
  check('FLOOR(-1E-200,-1E200)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP(-1000000000000001,-1) returns -1000000000000010', () => {
  check('ROUNDUP(-1000000000000001,-1)', -1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN(-1000000000000009,-1) returns -1000000000000000', () => {
  check('ROUNDDOWN(-1000000000000009,-1)', -1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC(1000000000000009,0) returns 1000000000000009', () => {
  check('TRUNC(1000000000000009,0)', 1000000000000009, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP(1,-1E100) returns error(#NUM!)', () => {
  check('ROUNDUP(1,-1E100)', error('#NUM!'), []);
});

// ECMA-376 Part 1, 18.17.7.111.
test('EVEN(5E-324) returns 2', () => {
  check('EVEN(5E-324)', 2, []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(-1000000000000005,-10) returns -1000000000000010', () => {
  check('MROUND(-1000000000000005,-10)', -1000000000000010, []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(-1000000000000009,10) returns -1000000000000000', () => {
  check('CEILING(-1000000000000009,10)', -1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(-1000000000000009,-10) returns -1000000000000000', () => {
  check('FLOOR(-1000000000000009,-10)', -1000000000000000, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(0.35,0.01) returns 0', () => {
  check('MOD(0.35,0.01)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(0.59,0.01) returns 0', () => {
  check('MOD(0.59,0.01)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-0.35,-0.01) returns 0', () => {
  check('MOD(-0.35,-0.01)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-0.357,0.01) returns 0.003', () => {
  check('MOD(-0.357,0.01)', 0.003, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(0.357,-0.01) returns -0.003', () => {
  check('MOD(0.357,-0.01)', -0.003, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(2^60,1000003) returns 709420', () => {
  check('MOD(2^60,1000003)', 709420, []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('IF(MOD(0.35,0.01)<0,"negative","ok") returns ok', () => {
  check('IF(MOD(0.35,0.01)<0,"negative","ok")', 'ok', []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('AND(MOD(0.59,0.01)>=0,MOD(0.59,0.01)<0.01) returns true', () => {
  check('AND(MOD(0.59,0.01)>=0,MOD(0.59,0.01)<0.01)', true, []);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT(0.6,0.2) returns 3', () => {
  check('QUOTIENT(0.6,0.2)', 3, []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(1234567890123457,0.5) returns 1234567890123457', () => {
  check('FLOOR(1234567890123457,0.5)', 1234567890123457, []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(1234567890123457,0.5) returns 1234567890123457', () => {
  check('CEILING(1234567890123457,0.5)', 1234567890123457, []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(2.5,0) returns 0', () => {
  check('ECMA.CEILING(2.5,0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(2.5,0) returns 0', () => {
  check('ISO.CEILING(2.5,0)', 0, []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(499,TRUE) returns CDXCIX', () => {
  check('ROMAN(499,TRUE)', 'CDXCIX', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(499,FALSE) returns ID', () => {
  check('ROMAN(499,FALSE)', 'ID', []);
});

// ECMA-376 Part 1, 18.17.7.222.
test('MULTINOMIAL(1.5,-1) returns error(#NUM!)', () => {
  check('MULTINOMIAL(1.5,-1)', error('#NUM!'), []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD compares the remainder of stored amounts with zero', () => {
  check('IF(MOD(Inputs!A1,Inputs!B1)=0,"whole","part")', 'whole', amounts);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD keeps a negative divisor sign for stored amounts', () => {
  check('MOD(Inputs!A2,Inputs!B2)', -0.007, amounts);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN reads a true cell as the classic form', () => {
  check('ROMAN(499,Inputs!C1)', 'CDXCIX', amounts);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN reads a false cell as the simplified form', () => {
  check('ROMAN(499,Inputs!C2)', 'ID', amounts);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN(1.1*3,1) returns 3.3', () => {
  check('ROUNDDOWN(1.1*3,1)', 3.3, []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP(4.35*100,0) returns 435', () => {
  check('ROUNDUP(4.35*100,0)', 435, []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(4.35*100,7) returns 434', () => {
  check('FLOOR(4.35*100,7)', 434, []);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT(6,5/3) returns 3', () => {
  check('QUOTIENT(6,5/3)', 3, []);
});

// ECMA-376 Part 1, 18.17.7.115.
test('FACT((0.1+0.2)*10) returns 6', () => {
  check('FACT((0.1+0.2)*10)', 6, []);
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN(5,(0.1+0.2)*10) returns 10', () => {
  check('COMBIN(5,(0.1+0.2)*10)', 10, []);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM((0.1+0.2)*10,2) returns 6', () => {
  check('LCM((0.1+0.2)*10,2)', 6, []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(99,4) returns IC', () => {
  check('ROMAN(99,4)', 'IC', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(48,3) returns VLIII', () => {
  check('ROMAN(48,3)', 'VLIII', []);
});

// ECMA-376 Part 1, 18.17.7.297.
test('SQRTPI(1.7976931348623157E308) returns 2.376472079762827e154', () => {
  check('SQRTPI(1.7976931348623157E308)', 2.376472079762827e154, []);
});

// ECMA-376 Part 1, 18.17.7.266.
test('RADIANS(1E308) returns 1.7453292519943295e306', () => {
  check('RADIANS(1E308)', 1.7453292519943295e306, []);
});

// ECMA-376 Part 1, 18.17.7.87.
test('DEGREES(1E306) returns 5.729577951308232e307', () => {
  check('DEGREES(1E306)', 5.729577951308232e307, []);
});

// The standard and the committed fixtures do not decide these calls. A refusal keeps the stored value.
// ECMA-376 Part 1, 18.17.7.218.
test('MOD(0.1+0.2,0.1) is refused', () => {
  refuse('MOD(0.1+0.2,0.1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(-1E-20,1) is refused', () => {
  refuse('MOD(-1E-20,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.169.
test('INT(4.35*100) is refused', () => {
  refuse('INT(4.35*100)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT(4.35*100,1) is refused', () => {
  refuse('QUOTIENT(4.35*100,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN(123456789012345.67,0) is refused', () => {
  refuse('ROUNDDOWN(123456789012345.67,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(2.5,0) is refused', () => {
  refuse('CEILING(2.5,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(5,0) is refused', () => {
  refuse('FLOOR(5,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(0,0) is refused', () => {
  refuse('FLOOR(0,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(5,0) is refused', () => {
  refuse('MROUND(5,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(0) is refused', () => {
  refuse('ROMAN(0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(950,1) is refused', () => {
  refuse('ROMAN(950,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.222.
test('MULTINOMIAL(2.9,1) is refused', () => {
  refuse('MULTINOMIAL(2.9,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC(4.35*100) is refused', () => {
  refuse('TRUNC(4.35*100)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN(4.35*100,0) is refused', () => {
  refuse('ROUNDDOWN(4.35*100,0)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP(1.1*3,1) is refused', () => {
  refuse('ROUNDUP(1.1*3,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR(4.35*100,1) is refused', () => {
  refuse('FLOOR(4.35*100,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING(1.1*3,0.1) is refused', () => {
  refuse('CEILING(1.1*3,0.1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING(1.1*3,0.1) is refused', () => {
  refuse('ECMA.CEILING(1.1*3,0.1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING(1.1*3,0.1) is refused', () => {
  refuse('ISO.CEILING(1.1*3,0.1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND(4.35*100,290) is refused', () => {
  refuse('MROUND(4.35*100,290)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT(5,5/3) is refused', () => {
  refuse('QUOTIENT(5,5/3)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD(9,1.000000000000004) is refused', () => {
  refuse('MOD(9,1.000000000000004)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN(4.35*100,1) is refused', () => {
  refuse('COMBIN(4.35*100,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.115.
test('FACT((0.7+0.1)*10) is refused', () => {
  refuse('FACT((0.7+0.1)*10)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.116.
test('FACTDOUBLE((0.7+0.1)*10) is refused', () => {
  refuse('FACTDOUBLE((0.7+0.1)*10)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD(4.35*100,5) is refused', () => {
  refuse('GCD(4.35*100,5)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM(4.35*100,1) is refused', () => {
  refuse('LCM(4.35*100,1)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(99,2) is refused', () => {
  refuse('ROMAN(99,2)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN(49,3) is refused', () => {
  refuse('ROMAN(49,3)', 'function-not-calculated', []);
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN refuses a product of stored amounts with two readings', () => {
  refuse('ROUNDDOWN(Inputs!A3*Inputs!B3,0)', 'function-not-calculated', amounts);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM refuses one empty cell', () => {
  refuse('LCM(Inputs!D1,36)', 'function-not-calculated', amounts);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM refuses a range with no number', () => {
  refuse('LCM(Inputs!D1:D3)', 'function-not-calculated', amounts);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD refuses a range with no number', () => {
  refuse('GCD(Inputs!D1:D3)', 'function-not-calculated', amounts);
});

// ECMA-376 Part 1, 18.17.7.222.
test('MULTINOMIAL refuses a range with no number', () => {
  refuse('MULTINOMIAL(Inputs!D1:D3)', 'function-not-calculated', amounts);
});
