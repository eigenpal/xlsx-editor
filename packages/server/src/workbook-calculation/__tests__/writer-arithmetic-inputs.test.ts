/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check as calculate, error, refuse, row, type Expected } from './writer-functions';

const data = [
  {
    name: 'Inputs',
    rows:
      row(1, [
        c('A1', 3),
        c('B1', 4),
        c('C1', -5),
        c('D1', '007'),
        c('F1', true),
        c('I1', 0),
        c('J1', 1),
        c('K1', 0.5),
        c('M1', '2'),
      ]) +
      row(2, [
        c('A2', 6),
        c('B2', 8),
        c('C2', -2),
        c('D2', '-12'),
        c('F2', false),
        c('I2', -1),
        c('J2', 2),
        c('K2', 0.25),
      ]) +
      row(3, [
        c('A3', 12),
        c('C3', -0.125),
        c('D3', 'no'),
        c('I3', 90),
        c('J3', 10),
        c('U3', '#DIV/0!', { t: 'e' }),
      ]) +
      row(4, [c('A4', 15), c('C4', 1234.5), c('I4', 180), c('U4', '#N/A', { t: 'e' })]),
  },
];

function check(formula: string, value: Expected, tolerance = 0) {
  calculate(formula, value, data, tolerance);
}

// ECMA-376 Part 1, 18.17.7.4.
test('ACOS saves the principal angle at minus one', () => {
  check('ACOS(Inputs!I2)', Math.PI);
});

// ECMA-376 Part 1, 18.17.7.5.
test('ACOSH saves the inverse at five quarters', () => {
  check('ACOSH(1+Inputs!K2)', Math.LN2, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.12.
test('ASIN saves one twelfth of a turn below zero', () => {
  check('ASIN(-Inputs!K1)', -Math.PI / 6, 2e-16);
});

// ECMA-376 Part 1, 18.17.7.13.
test('ASINH saves the inverse at three quarters', () => {
  check('ASINH(Inputs!K1+Inputs!K2)', Math.LN2, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.14.
test('ATAN saves the angle of a negative unit slope', () => {
  check('ATAN(Inputs!I2)', -Math.PI / 4);
});

// ECMA-376 Part 1, 18.17.7.15.
test('ATAN2 keeps the quadrant when both coordinates are negative', () => {
  check('ATAN2(Inputs!I2,Inputs!I2)', (-3 * Math.PI) / 4, 5e-16);
});

// ECMA-376 Part 1, 18.17.7.16.
test('ATANH saves half the natural log of three', () => {
  check('ATANH(Inputs!K1)', 0.5493061443340549, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.50.
test('COS saves the cosine of a half turn', () => {
  check('COS(RADIANS(Inputs!I4))', -1);
});

// ECMA-376 Part 1, 18.17.7.51.
test('COSH saves the half sum of two and its reciprocal', () => {
  check('COSH(LN(Inputs!J2))', 1.25, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.87.
test('DEGREES saves a quarter turn', () => {
  check('DEGREES(PI()/Inputs!J2)', 90);
});

// ECMA-376 Part 1, 18.17.7.113.
test('EXP inverts the natural log of two', () => {
  check('EXP(LN(Inputs!J2))', 2, 5e-16);
});

// ECMA-376 Part 1, 18.17.7.196.
test('LN saves the natural log of a square', () => {
  check('LN(Inputs!B1)', 2 * Math.LN2, 5e-16);
});

// ECMA-376 Part 1, 18.17.7.197.
test('LOG saves a negative result for a proper fraction', () => {
  check('LOG(Inputs!K2,Inputs!J2)', -2);
});

// ECMA-376 Part 1, 18.17.7.198.
test('LOG10 saves the exponent of the reciprocal of ten', () => {
  check('LOG10(1/Inputs!J3)', -1, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.252.
test('PI saves a full turn in radians', () => {
  check('2*PI()', 2 * Math.PI);
});

// ECMA-376 Part 1, 18.17.7.255.
test('POWER saves the sign of a negative base with odd exponent', () => {
  check('POWER(Inputs!C1,Inputs!A1)', -125);
});

// ECMA-376 Part 1, 18.17.7.266.
test('RADIANS saves a negative quarter turn', () => {
  check('RADIANS(-Inputs!I3)', -Math.PI / 2, 4e-16);
});

// ECMA-376 Part 1, 18.17.7.290.
test('SIN saves the sine of a negative quarter turn', () => {
  check('SIN(RADIANS(-Inputs!I3))', -1);
});

// ECMA-376 Part 1, 18.17.7.291.
test('SINH saves the half difference of two and its reciprocal', () => {
  check('SINH(LN(Inputs!J2))', 0.75, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.296.
test('SQRT saves the root of a fractional square', () => {
  check('SQRT(Inputs!K2)', 0.5);
});

// ECMA-376 Part 1, 18.17.7.297.
test('SQRTPI saves twice the square root of pi', () => {
  check('SQRTPI(Inputs!B1)', 3.544907701811032, 8e-16);
});

// ECMA-376 Part 1, 18.17.7.316.
test('TAN saves the slope of a downward diagonal', () => {
  check('TAN(-PI()/Inputs!B1)', -1, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.317.
test('TANH saves the ratio of three quarters to five quarters', () => {
  check('TANH(LN(Inputs!J2))', 0.6, 3e-16);
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN saves the number of unordered triples', () => {
  check('COMBIN(Inputs!A2,Inputs!A1)', 20);
});

// ECMA-376 Part 1, 18.17.7.111.
test('EVEN saves the next even integer below a negative odd integer', () => {
  check('EVEN(Inputs!C1)', -6);
});

// ECMA-376 Part 1, 18.17.7.115.
test('FACT saves the factorial after discarding the fraction', () => {
  check('FACT(Inputs!B1+Inputs!K1)', 24);
});

// ECMA-376 Part 1, 18.17.7.116.
test('FACTDOUBLE saves the product of descending even factors', () => {
  check('FACTDOUBLE(Inputs!A2)', 48);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD saves the common divisor of an entire column segment', () => {
  check('GCD(Inputs!A2:A4)', 3);
});

// ECMA-376 Part 1, 18.17.7.169.
test('INT saves the floor of a negative fraction', () => {
  check('INT(Inputs!C3)', -1);
});

// ECMA-376 Part 1, 18.17.7.190.
test('LCM saves the smallest common multiple across rows', () => {
  check('LCM(Inputs!A2:A4)', 60);
});

// ECMA-376 Part 1, 18.17.7.222.
test('MULTINOMIAL saves the number of arrangements of repeated groups', () => {
  check('MULTINOMIAL(Inputs!J1,Inputs!J2,Inputs!A1)', 60);
});

// ECMA-376 Part 1, 18.17.7.240.
test('ODD saves the negative odd neighbor of an even integer', () => {
  check('ODD(Inputs!C2)', -3);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD saves a nonzero remainder with the divisor sign', () => {
  check('MOD(Inputs!A4,Inputs!C2)', -1);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND saves a negative tie away from zero', () => {
  check('MROUND(Inputs!C1,Inputs!C2)', -6);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT saves the whole part of a negative quotient', () => {
  check('QUOTIENT(Inputs!C1,Inputs!J2)', -2);
});

// ECMA-376 Part 1, 18.17.7.104.
test('ECMA.CEILING saves the upward multiple for a negative input', () => {
  check('ECMA.CEILING(Inputs!C1,Inputs!B1)', -4);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING saves the upward multiple with negative significance', () => {
  check('ISO.CEILING(Inputs!C1,-Inputs!B1)', -4);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN saves subtractive notation for forty nine', () => {
  check('ROMAN(Inputs!A4+34,0)', 'XLIX');
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN saves the digits toward zero at a negative tie', () => {
  check('ROUNDDOWN(Inputs!C3,2)', -0.12);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP saves the digits away from zero at a negative tie', () => {
  check('ROUNDUP(Inputs!C3,2)', -0.13);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC saves a whole multiple of one hundred', () => {
  check('TRUNC(Inputs!C4,-2)', 1200);
});

// ECMA-376 Part 1, 18.17.7.289.
test('SIGN saves the sign of a proper fraction', () => {
  check('SIGN(Inputs!C3)', -1);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM saves the polynomial with exponents one three and five', () => {
  check('SERIESSUM(Inputs!J2,1,2,Inputs!A1:A3)', 438);
});

// ECMA-376 Part 1, 18.17.7.197.
test('LOG defaults to base ten for an omitted base', () => {
  check('LOG(Inputs!J3)', 1);
});

// ECMA-376 Part 1, 18.17.7.197.
test('LOG refuses a written empty base', () => {
  refuse('LOG(Inputs!J3,)', 'function-not-calculated', data);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC removes the fraction by default', () => {
  check('TRUNC(Inputs!C4)', 1234);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC uses zero places for a written empty argument', () => {
  check('TRUNC(-Inputs!C4,)', -1234);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING defaults to a positive unit step', () => {
  check('ISO.CEILING(-Inputs!C4)', -1234);
});

// ECMA-376 Part 1, 18.17.7.182.
test('ISO.CEILING uses a positive unit step for an empty significance', () => {
  check('ISO.CEILING(Inputs!C4,)', 1235);
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN uses classic notation without a form', () => {
  check('ROMAN(Inputs!A3)', 'XII');
});

// ECMA-376 Part 1, 18.17.7.277.
test('ROMAN refuses a written empty form', () => {
  refuse('ROMAN(Inputs!A3,)', 'function-not-calculated', data);
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN counts one empty choice', () => {
  check('COMBIN(Inputs!A2,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.116.
test('FACTDOUBLE uses one for an empty even product', () => {
  check('FACTDOUBLE(Inputs!I1)', 1);
});

// ECMA-376 Part 1, 18.17.7.115.
test('FACT uses one for an empty product', () => {
  check('FACT(Inputs!I1)', 1);
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD retains a signed remainder with an exact fractional divisor', () => {
  check('MOD(Inputs!C3,Inputs!K1)', 0.375);
});

// ECMA-376 Part 1, 18.17.7.255.
test('POWER keeps a subnormal result when the exponent is minus 1023', () => {
  check('POWER(Inputs!J2,-1023)', 2 ** -1023);
});

// ECMA-376 Part 1, 18.17.7.296.
test('SQRT extracts the exact square root of a small power of two', () => {
  check('SQRT(POWER(2,-1000))', 2 ** -500);
});

// ECMA-376 Part 1, 18.17.7.169.
test('INT uses zero for an absent cell', () => {
  check('INT(Inputs!U1)', 0);
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP converts the digits in a text cell', () => {
  check('ROUNDUP(Inputs!D1,-1)', 10);
});

// ECMA-376 Part 1, 18.17.7.221.
test('MROUND uses a logical true as a unit multiple', () => {
  check('MROUND(Inputs!B1+Inputs!K1,Inputs!F1)', 5);
});

// ECMA-376 Part 1, 18.17.7.255.
test('POWER uses a logical false as an exponent of zero', () => {
  check('POWER(Inputs!C1,Inputs!F2)', 1);
});

// ECMA-376 Part 1, 18.17.7.265.
test('QUOTIENT converts signed digit strings', () => {
  check('QUOTIENT(Inputs!D2,Inputs!A1)', -4);
});

// ECMA-376 Part 1, 18.17.7.289.
test('SIGN uses zero for a false cell', () => {
  check('SIGN(Inputs!F2)', 0);
});

// ECMA-376 Part 1, 18.17.7.332.
test('TRUNC converts a true cell to one decimal place', () => {
  check('TRUNC(Inputs!C3,Inputs!F1)', -0.1);
});

// ECMA-376 Part 1, 18.17.7.197.
test('LOG reads the base from a digit string', () => {
  check('LOG(Inputs!B1,Inputs!M1)', 2);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD converts an explicitly supplied digit string', () => {
  check('GCD("12",Inputs!A4)', 3);
});

// ECMA-376 Part 1, 18.17.7.296.
test('SQRT reads the first element of a constant array', () => {
  check('SQRT({9,25})', 3);
});

// ECMA-376 Part 1, 18.17.7.134.
test('GCD includes zero in an integer array', () => {
  check('GCD({0,6,18})', 6);
});

// ECMA-376 Part 1, 18.17.7.288.
test('SERIESSUM reads coefficients in row order', () => {
  check('SERIESSUM(-1,0,1,Inputs!A1:B2)', -3);
});

// ECMA-376 Part 1, 18.17.7.4.
test('ACOS rejects a value below the closed interval', () => {
  check('ACOS(Inputs!C2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.15.
test('ATAN2 keeps the error from the first coordinate', () => {
  check('ATAN2(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.218.
test('MOD returns the first input error before division', () => {
  check('MOD(Inputs!U3,Inputs!U4)', error('#DIV/0!'));
});

// ECMA-376 Part 1, 18.17.7.44.
test('COMBIN rejects a sample larger than its population', () => {
  check('COMBIN(Inputs!A1,Inputs!B1)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.255.
test('POWER prefers an input error to a conversion error', () => {
  check('POWER(Inputs!D3,Inputs!U4)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.280.
test('ROUNDUP returns an error from the digit count', () => {
  check('ROUNDUP(Inputs!C4,Inputs!U4)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.279.
test('ROUNDDOWN propagates the first of two errors', () => {
  check('ROUNDDOWN(Inputs!U4,Inputs!U3)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.297.
test('SQRTPI rejects an input below zero', () => {
  check('SQRTPI(Inputs!I2)', error('#NUM!'));
});

// ECMA-376 Part 1, 18.17.7.33.
test('CEILING rounds a negative input toward zero for a positive step', () => {
  check('CEILING(Inputs!C1,Inputs!B1)', -4);
});

// ECMA-376 Part 1, 18.17.7.125.
test('FLOOR rounds a negative input toward zero for a negative step', () => {
  check('FLOOR(Inputs!C1,Inputs!C2)', -4);
});
