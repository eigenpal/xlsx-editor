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

test('The ACOT function uses the principal angle of a positive unit', () => {
  check('_xlfn.ACOT(Inputs!J1)', Math.PI / 4, data, 0, regional);
});

test('The ACOTH function saves the negative inverse for minus two', () => {
  check('_xlfn.ACOTH(Inputs!C2)', -0.5493061443340549, data, 3e-16, regional);
});

test('The ARABIC function saves the value of a compound subtractive numeral', () => {
  check('_xlfn.ARABIC("MCMXCIV")', 1994, data, 0, regional);
});

test('The BASE function preserves leading zeroes of a padded ternary value', () => {
  check('_xlfn.BASE(Inputs!J3,Inputs!A1,6)', '000101', data, 0, regional);
});

test('The COMBINA function counts four choices with repetition from three types', () => {
  check('_xlfn.COMBINA(Inputs!A1,Inputs!B1)', 15, data, 0, regional);
});

test('The COT function saves the reciprocal of a negative unit slope', () => {
  check('_xlfn.COT(-PI()/Inputs!B1)', -1, data, 4e-16, regional);
});

test('The COTH function saves the reciprocal of three fifths', () => {
  check('_xlfn.COTH(LN(Inputs!J2))', 5 / 3, data, 5e-16, regional);
});

test('The CSC function saves the cosecant at a negative quarter turn', () => {
  check('_xlfn.CSC(-PI()/Inputs!J2)', -1, data, 0, regional);
});

test('The CSCH function saves the reciprocal of three quarters', () => {
  check('_xlfn.CSCH(LN(Inputs!J2))', 4 / 3, data, 5e-16, regional);
});

test('The DECIMAL function saves the octal value of a text cell', () => {
  check('_xlfn.DECIMAL(Inputs!L3,8)', 63, data, 0, regional);
});

test('The PERCENTOF function saves a subset fraction across a shared range', () => {
  check('_xlfn.PERCENTOF(Inputs!A1:A2,Inputs!A1:A4)', 0.25, data, 0, regional);
});

test('The SEC function saves a negative reciprocal cosine', () => {
  check('_xlfn.SEC(PI()*Inputs!J1)', -1, data, 0, regional);
});

test('The SECH function saves the reciprocal of five quarters', () => {
  check('_xlfn.SECH(LN(Inputs!J2))', 0.8, data, 3e-16, regional);
});

test('The CEILING.MATH function saves the selected multiple on the negative axis', () => {
  check('_xlfn.CEILING.MATH(Inputs!C1,Inputs!B1)', -4, data, 0, regional);
});

test('The CEILING.MATH function uses a unit step when significance is omitted', () => {
  check('_xlfn.CEILING.MATH(Inputs!C3)', 0, data, 0, regional);
});

test('The CEILING.MATH function refuses a written empty significance', () => {
  refuse('_xlfn.CEILING.MATH(Inputs!C3,)', 'function-not-calculated', data, regional);
});

test('The CEILING.MATH function accepts a positive step without a mode', () => {
  check('_xlfn.CEILING.MATH(Inputs!A1,Inputs!J2)', 4, data, 0, regional);
});

test('The CEILING.MATH function refuses an empty mode', () => {
  refuse('_xlfn.CEILING.MATH(Inputs!C1,Inputs!B1,)', 'function-not-calculated', data, regional);
});

test('The CEILING.MATH function refuses an unreviewed explicit mode', () => {
  refuse('_xlfn.CEILING.MATH(Inputs!C1,Inputs!B1,1)', 'function-not-calculated', data, regional);
});

test('The CEILING.PRECISE function saves the selected multiple on the negative axis', () => {
  check('_xlfn.CEILING.PRECISE(Inputs!C1,Inputs!B1)', -4, data, 0, regional);
});

test('The CEILING.PRECISE function uses a unit step when significance is omitted', () => {
  check('_xlfn.CEILING.PRECISE(Inputs!C3)', 0, data, 0, regional);
});

test('The CEILING.PRECISE function refuses a written empty significance', () => {
  refuse('_xlfn.CEILING.PRECISE(Inputs!C3,)', 'function-not-calculated', data, regional);
});

test('The FLOOR.MATH function saves the selected multiple on the negative axis', () => {
  check('_xlfn.FLOOR.MATH(Inputs!C1,Inputs!B1)', -8, data, 0, regional);
});

test('The FLOOR.MATH function uses a unit step when significance is omitted', () => {
  check('_xlfn.FLOOR.MATH(Inputs!C3)', -1, data, 0, regional);
});

test('The FLOOR.MATH function refuses a written empty significance', () => {
  refuse('_xlfn.FLOOR.MATH(Inputs!C3,)', 'function-not-calculated', data, regional);
});

test('The FLOOR.MATH function accepts a positive step without a mode', () => {
  check('_xlfn.FLOOR.MATH(Inputs!A1,Inputs!J2)', 2, data, 0, regional);
});

test('The FLOOR.MATH function refuses an empty mode', () => {
  refuse('_xlfn.FLOOR.MATH(Inputs!C1,Inputs!B1,)', 'function-not-calculated', data, regional);
});

test('The FLOOR.MATH function refuses an unreviewed explicit mode', () => {
  refuse('_xlfn.FLOOR.MATH(Inputs!C1,Inputs!B1,1)', 'function-not-calculated', data, regional);
});

test('The FLOOR.PRECISE function saves the selected multiple on the negative axis', () => {
  check('_xlfn.FLOOR.PRECISE(Inputs!C1,Inputs!B1)', -8, data, 0, regional);
});

test('The FLOOR.PRECISE function uses a unit step when significance is omitted', () => {
  check('_xlfn.FLOOR.PRECISE(Inputs!C3)', -1, data, 0, regional);
});

test('The FLOOR.PRECISE function refuses a written empty significance', () => {
  refuse('_xlfn.FLOOR.PRECISE(Inputs!C3,)', 'function-not-calculated', data, regional);
});

test('The BASE function omits leading padding when width is absent', () => {
  check('_xlfn.BASE(Inputs!J3,2)', '1010', data, 0, regional);
});

test('The BASE function refuses an explicit empty width', () => {
  refuse('_xlfn.BASE(Inputs!J3,2,)', 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.23.
test('The BESSELI function saves the series value at two', () => {
  check('BESSELI(Inputs!J2,Inputs!J1)', 1.590636854637329, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.23.
test('The BESSELI function truncates the order toward zero', () => {
  check('BESSELI(Inputs!J2,Inputs!J1+Inputs!K2)', 1.590636854637329, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.23.
test('The BESSELI function retains the first argument error before the order error', () => {
  check('BESSELI(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.24.
test('The BESSELJ function saves the series value at two', () => {
  check('BESSELJ(Inputs!J2,Inputs!J1)', 0.5767248077568734, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.24.
test('The BESSELJ function truncates the order toward zero', () => {
  check('BESSELJ(Inputs!J2,Inputs!J1+Inputs!K2)', 0.5767248077568734, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.24.
test('The BESSELJ function retains the first argument error before the order error', () => {
  check('BESSELJ(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.25.
test('The BESSELK function saves the series value at two', () => {
  check('BESSELK(Inputs!J2,Inputs!I1)', 0.11389387274953344, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.25.
test('The BESSELK function truncates the order toward zero', () => {
  check('BESSELK(Inputs!J2,Inputs!I1+Inputs!K2)', 0.11389387274953344, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.25.
test('The BESSELK function retains the first argument error before the order error', () => {
  check('BESSELK(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.26.
test('The BESSELY function saves the series value at two', () => {
  check('BESSELY(Inputs!J2,Inputs!I1)', 0.5103756726497451, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.26.
test('The BESSELY function truncates the order toward zero', () => {
  check('BESSELY(Inputs!J2,Inputs!I1+Inputs!K2)', 0.5103756726497451, data, 2e-15, regional);
});

// ECMA-376 Part 1, 18.17.7.26.
test('The BESSELY function retains the first argument error before the order error', () => {
  check('BESSELY(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function saves the integral at a quarter', () => {
  check('ERF(Inputs!K2)', 0.27632639016823696, data, 5e-16, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function keeps an error from a referenced bound', () => {
  check('ERF(Inputs!U3)', error('#DIV/0!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.109.
test('The ERFC function saves the integral at a quarter', () => {
  check('ERFC(Inputs!K2)', 0.7236736098317631, data, 5e-16, regional);
});

// ECMA-376 Part 1, 18.17.7.109.
test('The ERFC function keeps an error from a referenced bound', () => {
  check('ERFC(Inputs!U3)', error('#DIV/0!'), data, 0, regional);
});

test('The ERF.PRECISE function saves the integral at a quarter', () => {
  check('_xlfn.ERF.PRECISE(Inputs!K2)', 0.27632639016823696, data, 5e-16, regional);
});

test('The ERF.PRECISE function keeps an error from a referenced bound', () => {
  check('_xlfn.ERF.PRECISE(Inputs!U3)', error('#DIV/0!'), data, 0, regional);
});

test('The ERFC.PRECISE function saves the integral at a quarter', () => {
  check('_xlfn.ERFC.PRECISE(Inputs!K2)', 0.7236736098317631, data, 5e-16, regional);
});

test('The ERFC.PRECISE function keeps an error from a referenced bound', () => {
  check('_xlfn.ERFC.PRECISE(Inputs!U3)', error('#DIV/0!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function integrates from zero without an upper bound', () => {
  check('ERF(Inputs!K1)', 0.5204998778130465, data, 7e-16, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function uses the lower argument alone for an empty upper bound', () => {
  check('ERF(Inputs!J1,)', 0.8427007929497149, data, 7e-16, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function returns zero between equal bounds', () => {
  check('ERF(Inputs!K2,Inputs!K2)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.108.
test('The ERF function prefers the leftmost error of two failing bounds', () => {
  check('ERF(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function saves equality at a negative integer', () => {
  check('DELTA(Inputs!C2,-Inputs!J2)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function keeps the threshold as an inclusive endpoint', () => {
  check('GESTEP(Inputs!K2,Inputs!K2)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function compares zero to the default second operand', () => {
  check('DELTA(Inputs!I1)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function rejects a negative fraction against the default step', () => {
  check('GESTEP(Inputs!C3)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function uses zero for an empty second operand', () => {
  check('DELTA(Inputs!I1,)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function compares an exact zero to the empty step', () => {
  check('GESTEP(Inputs!I1,)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function converts a logical false to zero', () => {
  check('DELTA(Inputs!F2,Inputs!I1)', 1, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function uses zero as the step for an absent cell', () => {
  check('GESTEP(Inputs!I2,Inputs!U1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.88.
test('The DELTA function propagates the first of two errors', () => {
  check('DELTA(Inputs!U3,Inputs!U4)', error('#DIV/0!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.136.
test('The GESTEP function propagates a step error before converting text', () => {
  check('GESTEP(Inputs!D3,Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function saves the number of seconds in a quarter day', () => {
  check('CONVERT(Inputs!K2,"day","sec")', 21600, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function uses the common temperature at minus forty', () => {
  check('CONVERT(-40,"C","F")', -40, data, 1e-13, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function converts a digit string to a metric length', () => {
  check('CONVERT(Inputs!D1,"km","m")', 7000, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function reads one amount from the intersecting row', () => {
  check('CONVERT(Inputs!A1:A4,"m","cm")', 300, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48. The example gives 283.4951521 grams for ten ounces.
test('The CONVERT function saves the stated mass of an avoirdupois ounce', () => {
  check('CONVERT(Inputs!J3,"ozm","g")', 283.4951521, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function counts sixteen ounces in a pound', () => {
  check('CONVERT(Inputs!J1,"lbm","ozm")', 16, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function keeps a finite length near the largest number', () => {
  check('CONVERT(1E308,"ft","m")', 3.048e307, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function rejects a unit outside the defined values', () => {
  check('CONVERT(Inputs!J1,"mph","m")', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function refuses the metric mass of a pound', () => {
  refuse('CONVERT(Inputs!J1,"lbm","kg")', 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function refuses a prefix on an unclassified pressure unit', () => {
  refuse('CONVERT(Inputs!J1,"matm","atm")', 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function refuses a number with a fraction', () => {
  refuse('DEC2BIN(5.9)', 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.25 and 18.17.7.26.
test('The BESSELK and BESSELY functions refuse zero and negative arguments', () => {
  for (const formula of [
    'BESSELK(Inputs!I1,0)',
    'BESSELK(Inputs!I2,0)',
    'BESSELY(Inputs!I1,0)',
    'BESSELY(Inputs!I2,0)',
  ])
    refuse(formula, 'function-not-calculated', data, regional);
});

// ECMA-376 Part 1, 18.17.7.48.
test('The CONVERT function returns the leftmost of two unit errors', () => {
  check('CONVERT(Inputs!A1,Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITAND function preserves the high bit above a 32 bit word', () => {
  check('_xlfn.BITAND(2^45+7,2^45+3)', 35184372088835, data, 0, regional);
});

test('The BITOR function joins disjoint high and low bits', () => {
  check('_xlfn.BITOR(2^46,Inputs!J4)', 70368744177919, data, 0, regional);
});

test('The BITXOR function cancels the shared high bit', () => {
  check('_xlfn.BITXOR(2^46+Inputs!B1,2^46+Inputs!A1)', 7, data, 0, regional);
});

test('The BITLSHIFT function moves a two bit pattern into the high positions', () => {
  check('_xlfn.BITLSHIFT(Inputs!A1,46)', 211106232532992, data, 0, regional);
});

test('The BITRSHIFT function drops the lower bits from a wide integer', () => {
  check('_xlfn.BITRSHIFT(2^47+Inputs!J4,46)', 2, data, 0, regional);
});

test('The BITAND function returns the first input error before reading two numbers', () => {
  check('_xlfn.BITAND(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITAND function refuses a first operand outside 48 bits', () => {
  refuse('_xlfn.BITAND(2^48,Inputs!J1)', 'function-not-calculated', data, regional);
});

test('The BITOR function returns the first input error before reading two numbers', () => {
  check('_xlfn.BITOR(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITOR function refuses a first operand outside 48 bits', () => {
  refuse('_xlfn.BITOR(2^48,Inputs!J1)', 'function-not-calculated', data, regional);
});

test('The BITXOR function returns the first input error before reading two numbers', () => {
  check('_xlfn.BITXOR(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITXOR function refuses a first operand outside 48 bits', () => {
  refuse('_xlfn.BITXOR(2^48,Inputs!J1)', 'function-not-calculated', data, regional);
});

test('The BITLSHIFT function returns the first input error before reading two numbers', () => {
  check('_xlfn.BITLSHIFT(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITLSHIFT function refuses a first operand outside 48 bits', () => {
  refuse('_xlfn.BITLSHIFT(2^48,Inputs!J1)', 'function-not-calculated', data, regional);
});

test('The BITRSHIFT function returns the first input error before reading two numbers', () => {
  check('_xlfn.BITRSHIFT(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

test('The BITRSHIFT function refuses a first operand outside 48 bits', () => {
  refuse('_xlfn.BITRSHIFT(2^48,Inputs!J1)', 'function-not-calculated', data, regional);
});

test('The BITAND function converts a string of decimal digits before masking', () => {
  check('_xlfn.BITAND(Inputs!D1,Inputs!A1)', 3, data, 0, regional);
});

test('The BITRSHIFT function uses a logical true as a one bit shift', () => {
  check('_xlfn.BITRSHIFT(Inputs!J4,Inputs!F1)', 127, data, 0, regional);
});

test('The BITLSHIFT function uses an absent cell as zero', () => {
  check('_xlfn.BITLSHIFT(Inputs!U1,Inputs!B1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function saves left padding up to a ten digit width', () => {
  check('BIN2OCT(Inputs!L1,10)', '0000000053', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function uses the shortest positive form without width', () => {
  check('BIN2OCT(Inputs!L1)', '53', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function uses the shortest form with a written empty width', () => {
  check('BIN2OCT(Inputs!L1,)', '53', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function ignores a valid narrow width for minus one', () => {
  check('BIN2OCT("1111111111",1)', '7777777777', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function truncates a fractional width before padding', () => {
  check('BIN2OCT(Inputs!L1,9.75)', '000000053', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function treats a blank width cell as zero', () => {
  check('BIN2OCT(Inputs!L1,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.31.
test('The BIN2OCT function uses the first of two argument errors', () => {
  check('BIN2OCT(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function saves left padding up to a ten digit width', () => {
  check('BIN2HEX(Inputs!L1,10)', '000000002B', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function uses the shortest positive form without width', () => {
  check('BIN2HEX(Inputs!L1)', '2B', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function uses the shortest form with a written empty width', () => {
  check('BIN2HEX(Inputs!L1,)', '2B', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function ignores a valid narrow width for minus one', () => {
  check('BIN2HEX("1111111111",1)', 'FFFFFFFFFF', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function truncates a fractional width before padding', () => {
  check('BIN2HEX(Inputs!L1,9.75)', '00000002B', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function treats a blank width cell as zero', () => {
  check('BIN2HEX(Inputs!L1,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.30.
test('The BIN2HEX function uses the first of two argument errors', () => {
  check('BIN2HEX(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function saves the decimal value of a digit string', () => {
  check('BIN2DEC(Inputs!L1)', 43, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function reads the minimum signed ten digit pattern', () => {
  check('BIN2DEC("1000000000")', -512, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function reads an absent cell as zero', () => {
  check('BIN2DEC(Inputs!U1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.29.
test('The BIN2DEC function propagates an error stored in the digit cell', () => {
  check('BIN2DEC(Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function saves left padding up to a ten digit width', () => {
  check('OCT2BIN(Inputs!L3,10)', '0000111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function uses the shortest positive form without width', () => {
  check('OCT2BIN(Inputs!L3)', '111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function uses the shortest form with a written empty width', () => {
  check('OCT2BIN(Inputs!L3,)', '111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function ignores a valid narrow width for minus one', () => {
  check('OCT2BIN("7777777777",1)', '1111111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function truncates a fractional width before padding', () => {
  check('OCT2BIN(Inputs!L3,9.75)', '000111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function treats a blank width cell as zero', () => {
  check('OCT2BIN(Inputs!L3,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.237.
test('The OCT2BIN function uses the first of two argument errors', () => {
  check('OCT2BIN(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function saves left padding up to a ten digit width', () => {
  check('OCT2HEX(Inputs!L3,10)', '000000003F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function uses the shortest positive form without width', () => {
  check('OCT2HEX(Inputs!L3)', '3F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function uses the shortest form with a written empty width', () => {
  check('OCT2HEX(Inputs!L3,)', '3F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function ignores a valid narrow width for minus one', () => {
  check('OCT2HEX("7777777777",1)', 'FFFFFFFFFF', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function truncates a fractional width before padding', () => {
  check('OCT2HEX(Inputs!L3,9.75)', '00000003F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function treats a blank width cell as zero', () => {
  check('OCT2HEX(Inputs!L3,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.239.
test('The OCT2HEX function uses the first of two argument errors', () => {
  check('OCT2HEX(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function saves the decimal value of a digit string', () => {
  check('OCT2DEC(Inputs!L3)', 63, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function reads the minimum signed ten digit pattern', () => {
  check('OCT2DEC("4000000000")', -536870912, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function reads an absent cell as zero', () => {
  check('OCT2DEC(Inputs!U1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.238.
test('The OCT2DEC function propagates an error stored in the digit cell', () => {
  check('OCT2DEC(Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function saves left padding up to a ten digit width', () => {
  check('HEX2BIN(Inputs!L2,10)', '0011111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function uses the shortest positive form without width', () => {
  check('HEX2BIN(Inputs!L2)', '11111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function uses the shortest form with a written empty width', () => {
  check('HEX2BIN(Inputs!L2,)', '11111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function ignores a valid narrow width for minus one', () => {
  check('HEX2BIN("FFFFFFFFFF",1)', '1111111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function truncates a fractional width before padding', () => {
  check('HEX2BIN(Inputs!L2,9.75)', '011111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function treats a blank width cell as zero', () => {
  check('HEX2BIN(Inputs!L2,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.140.
test('The HEX2BIN function uses the first of two argument errors', () => {
  check('HEX2BIN(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function saves left padding up to a ten digit width', () => {
  check('HEX2OCT(Inputs!L2,10)', '0000000377', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function uses the shortest positive form without width', () => {
  check('HEX2OCT(Inputs!L2)', '377', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function uses the shortest form with a written empty width', () => {
  check('HEX2OCT(Inputs!L2,)', '377', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function ignores a valid narrow width for minus one', () => {
  check('HEX2OCT("FFFFFFFFFF",1)', '7777777777', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function truncates a fractional width before padding', () => {
  check('HEX2OCT(Inputs!L2,9.75)', '000000377', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function treats a blank width cell as zero', () => {
  check('HEX2OCT(Inputs!L2,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.142.
test('The HEX2OCT function uses the first of two argument errors', () => {
  check('HEX2OCT(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function saves the decimal value of a digit string', () => {
  check('HEX2DEC(Inputs!L2)', 255, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function reads the minimum signed ten digit pattern', () => {
  check('HEX2DEC("8000000000")', -549755813888, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function reads an absent cell as zero', () => {
  check('HEX2DEC(Inputs!U1)', 0, data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.141.
test('The HEX2DEC function propagates an error stored in the digit cell', () => {
  check('HEX2DEC(Inputs!U4)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function saves left padding up to a ten digit width', () => {
  check('DEC2BIN(Inputs!A4,10)', '0000001111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function uses the shortest positive form without width', () => {
  check('DEC2BIN(Inputs!A4)', '1111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function uses the shortest form with a written empty width', () => {
  check('DEC2BIN(Inputs!A4,)', '1111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function ignores a valid narrow width for minus one', () => {
  check('DEC2BIN(Inputs!I2,1)', '1111111111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function truncates a fractional width before padding', () => {
  check('DEC2BIN(Inputs!A4,9.75)', '000001111', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function treats a blank width cell as zero', () => {
  check('DEC2BIN(Inputs!A4,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.84.
test('The DEC2BIN function uses the first of two argument errors', () => {
  check('DEC2BIN(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function saves left padding up to a ten digit width', () => {
  check('DEC2OCT(Inputs!A4,10)', '0000000017', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function uses the shortest positive form without width', () => {
  check('DEC2OCT(Inputs!A4)', '17', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function uses the shortest form with a written empty width', () => {
  check('DEC2OCT(Inputs!A4,)', '17', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function ignores a valid narrow width for minus one', () => {
  check('DEC2OCT(Inputs!I2,1)', '7777777777', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function truncates a fractional width before padding', () => {
  check('DEC2OCT(Inputs!A4,9.75)', '000000017', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function treats a blank width cell as zero', () => {
  check('DEC2OCT(Inputs!A4,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.86.
test('The DEC2OCT function uses the first of two argument errors', () => {
  check('DEC2OCT(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function saves left padding up to a ten digit width', () => {
  check('DEC2HEX(Inputs!A4,10)', '000000000F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function uses the shortest positive form without width', () => {
  check('DEC2HEX(Inputs!A4)', 'F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function uses the shortest form with a written empty width', () => {
  check('DEC2HEX(Inputs!A4,)', 'F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function ignores a valid narrow width for minus one', () => {
  check('DEC2HEX(Inputs!I2,1)', 'FFFFFFFFFF', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function truncates a fractional width before padding', () => {
  check('DEC2HEX(Inputs!A4,9.75)', '00000000F', data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function treats a blank width cell as zero', () => {
  check('DEC2HEX(Inputs!A4,Inputs!U1)', error('#NUM!'), data, 0, regional);
});

// ECMA-376 Part 1, 18.17.7.85.
test('The DEC2HEX function uses the first of two argument errors', () => {
  check('DEC2HEX(Inputs!U4,Inputs!U3)', error('#N/A'), data, 0, regional);
});
