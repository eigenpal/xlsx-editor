/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The trigonometric, exponential and power calls of the arithmetic family. A rule of n compares
// the first n significant digits: the digits of the stated example of the subclause, or 15 for a
// value whose text has 15 significant digits.
import { describe, expect, test } from 'bun:test';
import { check, PROBES, run, value } from './eval';

describe('arithmetic family: inverse trigonometric calls', () => {
  test('ACOS and ASIN: examples, coercion, implicit intersection and the domain [-1,+1]', () => {
    check([
      ['ACOS(-1)', 3.141592654, 10],
      ['ACOS(0)', 1.570796327, 10],
      ['ACOS(1)', 0],
      ['ACOS(0.5)', 1.0471975511966, 15],
      ['ACOS(Z1)', 1.5707963267949, 15],
      ['ACOS(Z2)', 0],
      ['ACOS(Z3)', '#NUM!'],
      ['ACOS(Z4)', '#VALUE!'],
      ['ACOS(Z5)', '#N/A'],
      ['ACOS(Y1:Y3)', '#NUM!'],
      ['ACOS(1.0000001)', '#NUM!'],
      ['ACOS(-1.0000001)', '#NUM!'],
      ['ASIN(-1)', -1.570796327, 10],
      ['ASIN(0)', 0],
      ['ASIN(1)', 1.570796327, 10],
      ['ASIN(0.5)', 0.523598775598299, 15],
      ['ASIN(Z1)', 0],
      ['ASIN(Z2)', 1.5707963267949, 15],
      ['ASIN(Z3)', '#NUM!'],
      ['ASIN(Z4)', '#VALUE!'],
      ['ASIN(Y1:Y3)', '#NUM!'],
      ['ASIN(1.0000001)', '#NUM!'],
    ]);
  });

  test('ATAN and ATAN2: examples, quadrants and both coordinates zero', () => {
    check([
      ['ATAN(-1)', -0.785398163, 9],
      ['ATAN(0)', 0],
      ['ATAN(1)', 0.785398163, 9],
      // The example of 18.17.7.14 prints 1.471127674 for ATAN(-10): the arc tangent is odd.
      ['ATAN(-10)', -1.47112767430373, 15],
      ['ATAN(10)', 1.471127674, 10],
      ['ATAN(0.5)', 0.463647609000806, 15],
      ['ATAN(Z3)', 1.10714871779409, 15],
      ['ATAN(1E+300)', 1.5707963267949, 15],
      ['ATAN2(1,1)', 0.785398163, 9],
      ['ATAN2(-2,2)', 2.35619449, 9],
      ['ATAN2(3,-3)', -0.785398163, 9],
      ['ATAN2(Z1,1)', 1.5707963267949, 15],
      ['ATAN2(Z2,1)', 0.785398163397448, 15],
      ['ATAN2(Z3,1)', 0.463647609000806, 15],
      ['ATAN2(Z4,1)', '#VALUE!'],
      ['ATAN2(Z5,1)', '#N/A'],
      ['ATAN2(1,Z1)', 0],
      ['ATAN2(1,Z3)', 1.10714871779409, 15],
      ['ATAN2(1,Y1:Y3)', 1.10714871779409, 15],
      ['ATAN2(-1,0)', 3.14159265358979, 15],
      ['ATAN2(0,-1)', -1.5707963267949, 15],
      // 18.17.7.15: both coordinates zero is #DIV/0!.
      ['ATAN2(0,0)', '#DIV/0!'],
      ['ATAN2(Z1,Z1)', '#DIV/0!'],
    ]);
  });
});

describe('arithmetic family: hyperbolic calls', () => {
  test('ACOSH, ASINH and ATANH with their stated domains', () => {
    check([
      ['ACOSH(1)', 0],
      ['ACOSH(10)', 2.993222846, 10],
      ['ACOSH(100)', 5.298292366, 10],
      ['ACOSH(2)', 1.31695789692482, 15],
      ['ACOSH(Z2)', 0],
      ['ACOSH(Z3)', 1.31695789692482, 15],
      ['ACOSH(Y1:Y3)', 1.31695789692482, 15],
      ['ACOSH(1E+300)', 691.468675078774, 15],
      // 18.17.7.5: x < 1 is #NUM!, an empty value too (0).
      ['ACOSH(0.9999)', '#NUM!'],
      ['ACOSH(Z1)', '#NUM!'],
      ['ACOSH(Z4)', '#VALUE!'],
      ['ASINH(1)', 0.881373587, 9],
      ['ASINH(10)', 2.99822295, 9],
      ['ASINH(100)', 5.298342366, 10],
      ['ASINH(0.5)', 0.481211825, 9],
      ['ASINH(Z2)', 0.881373587019543, 15],
      ['ASINH(Z3)', 1.44363547517881, 15],
      ['ASINH(-1E+300)', -691.468675078774, 15],
      ['ASINH(0)', 0],
      ['ATANH(-0.999999)', -7.254328619, 10],
      ['ATANH(0)', 0],
      ['ATANH(0.999999)', 7.254328619, 10],
      ['ATANH(0.5)', 0.549306144334055, 15],
      // 18.17.7.16: outside [-1,+1] is #NUM!; at -1 and +1 the result is not finite (18.17.5.4).
      ['ATANH(1)', '#NUM!'],
      ['ATANH(-1)', '#NUM!'],
      ['ATANH(Z2)', '#NUM!'],
      ['ATANH(Y1:Y3)', '#NUM!'],
      ['ATANH(Z4)', '#VALUE!'],
    ]);
  });

  test('COSH, SINH and TANH, and a result too large to represent', () => {
    check([
      ['COSH(-1)', 1.543080635, 10],
      ['COSH(0)', 1],
      ['COSH(1)', 1.543080635, 10],
      ['COSH(Z3)', 3.76219569108363, 15],
      ['COSH(711)', '#NUM!'],
      ['SINH(1)', 1.175201194, 10],
      ['SINH(10)', 11013.23287, 10],
      ['SINH(100)', 1.34406e43, 6],
      ['SINH(Z3)', 3.62686040784702, 15],
      ['SINH(0)', 0],
      ['SINH(-711)', '#NUM!'],
      ['TANH(-1)', -0.761594156, 9],
      ['TANH(0)', 0],
      ['TANH(1)', 0.761594156, 9],
      ['TANH(Z3)', 0.964027580075817, 15],
      ['TANH(1000)', 1],
    ]);
  });
});

describe('arithmetic family: circular calls and angles', () => {
  test('COS, SIN, TAN, PI, DEGREES and RADIANS', () => {
    check([
      ['COS(-1)', 0.540302306, 9],
      ['COS(0)', 1],
      ['COS(1)', 0.540302306, 9],
      ['COS(Z3)', -0.416146836547142, 15],
      ['COS(PI())', -1],
      ['COS(1E+15)', -0.51319373778697, 15],
      ['SIN(-1)', -0.841470985, 9],
      ['SIN(0)', 0],
      ['SIN(1)', 0.841470985, 9],
      ['SIN(Z3)', 0.909297426825682, 15],
      ['SIN(PI())', 1.22464679914735e-16, 15],
      ['SIN(1E+15)', 0.858272793170236, 15],
      ['TAN(-1)', -1.557407725, 10],
      ['TAN(0)', 0],
      ['TAN(1)', 1.557407725, 10],
      ['TAN(Z3)', -2.18503986326152, 15],
      ['TAN(PI()/2)', 16331239353195400, 15],
      ['PI()', 3.141592654, 10],
      ['PI()/2', 1.570796327, 10],
      ['PI()*(2.5^2)', 19.63495408, 10],
      ['PI()*2', 6.28318530717959, 15],
      ['DEGREES(2 * PI())', 360],
      ['DEGREES(PI())', 180],
      ['DEGREES(PI()/2)', 90],
      ['DEGREES(8.5)', 487.0141259, 10],
      ['DEGREES(1)', 57.2957795130823, 15],
      ['DEGREES(Z3)', 114.591559026165, 15],
      ['DEGREES(-PI())', -180],
      ['DEGREES(Z4)', '#VALUE!'],
      ['RADIANS(360)', 6.283185307, 10],
      ['RADIANS(270)', 4.71238898, 9],
      ['RADIANS(45)', 0.785398163, 9],
      ['RADIANS(8.5)', 0.148352986, 9],
      ['RADIANS(180)', 3.14159265358979, 15],
      ['RADIANS(Z2)', 0.0174532925199433, 15],
      ['RADIANS(-180)', -3.14159265358979, 15],
      ['RADIANS(0)', 0],
    ]);
  });
});

describe('arithmetic family: exponential, logarithm, power and root calls', () => {
  test('EXP, LN and LOG10 with the domain x > 0', () => {
    check([
      ['EXP(-1)', 0.367879441, 9],
      ['EXP(0)', 1],
      ['EXP(1)', 2.718281828, 10],
      ['EXP(2)', 7.389056099, 10],
      ['EXP(Z3)', 7.38905609893065, 15],
      ['EXP(709)', 8.21840746155497e307, 15],
      ['EXP(710)', '#NUM!'],
      ['EXP(-746)', 0],
      ['LN(86)', 4.454347296, 10],
      ['LN(2.7182818)', 0.99999999, 8],
      ['LN(EXP(3))', 3],
      ['LN(Z2)', 0],
      ['LN(Z3)', 0.693147180559945, 15],
      ['LN(1E-300)', -690.775527898214, 15],
      // 18.17.7.196: zero or a negative x is #NUM!.
      ['LN(0)', '#NUM!'],
      ['LN(-1)', '#NUM!'],
      ['LN(Z1)', '#NUM!'],
      ['LOG10(86)', 1.934498451, 10],
      ['LOG10(10)', 1],
      ['LOG10(1E5)', 5],
      ['LOG10(10^5)', 5],
      ['LOG10(Z3)', 0.301029995663981, 15],
      ['LOG10(1E-300)', -300],
      ['LOG10(0)', '#NUM!'],
      ['LOG10(Z1)', '#NUM!'],
    ]);
  });

  test('LOG: omitted base, base errors in their stated order, and a refused empty base', () => {
    check([
      ['LOG(10)', 1],
      ['LOG(8,2)', 3],
      ['LOG(86,2.7182818)', 4.454347343, 10],
      // The 15-digit text of this value ends in 3; the double log10(8) is within one unit of the
      // last place of it, so the case compares 14 digits.
      ['LOG(8)', 0.90308998699194, 14],
      ['LOG(Z2,2)', 0],
      ['LOG(Z3,2)', 1],
      ['LOG(8,Z3)', 3],
      ['LOG(8,Y1:Y3)', 3],
      ['LOG(1,10)', 0],
      ['LOG(Z4,2)', '#VALUE!'],
      ['LOG(8,Z5)', '#N/A'],
      // 18.17.7.197: x or base of zero or less is #NUM!, and base 1 is #DIV/0!.
      ['LOG(Z1,2)', '#NUM!'],
      ['LOG(-8,2)', '#NUM!'],
      ['LOG(0)', '#NUM!'],
      ['LOG(8,0)', '#NUM!'],
      ['LOG(8,Z1)', '#NUM!'],
      ['LOG(8,1)', '#DIV/0!'],
      ['LOG(8,Z2)', '#DIV/0!'],
      ['LOG(0,1)', '#NUM!'],
      // An empty base has no evidence: the call is refused before any argument is read.
      ['LOG(8,)', 'function-not-calculated LOG'],
    ]);
  });

  test('DEGREES, RADIANS and SQRTPI: a product past the double range on the way', () => {
    // Each literal is the exact quotient, product or root, rounded to 15 significant digits.
    check([
      ['DEGREES(1E306)', 5.72957795130823e307, 15],
      ['DEGREES(-1E306)', -5.72957795130823e307, 15],
      ['DEGREES(3E306)', 1.71887338539247e308, 15],
      ['DEGREES(1E307)', '#NUM!'],
      ['RADIANS(1E308)', 1.74532925199433e306, 15],
      ['SQRTPI(1E308)', 1.77245385090552e154, 15],
      ['SQRTPI(1.7976931348623157E308)', 2.37647207976283e154, 15],
      ['SQRTPI(-1E308)', '#NUM!'],
    ]);
  });

  test('POWER, SQRT and SQRTPI with their stated domains', () => {
    check([
      ['POWER(2,3)', 8],
      ['POWER(2,0.5)', 1.414213562, 10],
      ['POWER(-1.234,5.0)', -2.861381721, 10],
      ['POWER(1.234,5.1)', 2.922182358, 10],
      ['POWER(Z1,3)', 0],
      ['POWER(Z2,3)', 1],
      ['POWER(Z3,3)', 8],
      ['POWER(2,Z1)', 1],
      ['POWER(2,Z2)', 2],
      ['POWER(2,Y1:Y3)', 4],
      ['POWER(Z4,3)', '#VALUE!'],
      // 18.17.7.255: 0 to a power of 0 or less is #DIV/0!, and a negative base with a fraction
      // is #NUM!. The `^` operator keeps its own reading (design D3).
      ['POWER(0,0)', '#DIV/0!'],
      ['POWER(0,-1)', '#DIV/0!'],
      ['POWER(-8,1/3)', '#NUM!'],
      ['POWER(-1,0.5)', '#NUM!'],
      ['POWER(-2,3)', -8],
      ['POWER(10,309)', '#NUM!'],
      ['0^0', 1],
      ['SQRT(2)', 1.414213562, 10],
      ['SQRT(5)', 2.236067977, 10],
      ['SQRT(16)', 4],
      ['SQRT(Z3)', 1.4142135623731, 15],
      ['SQRT(0)', 0],
      ['SQRT(-1)', '#NUM!'],
      ['SQRTPI(1)', 1.772453851, 10],
      ['SQRTPI(2)', 2.506628275, 10],
      ['SQRTPI(Z2)', 1.77245385090552, 15],
      ['SQRTPI(0)', 0],
      ['SQRTPI(-1)', '#NUM!'],
    ]);
  });

  test('SIGN', () => {
    check([
      ['SIGN(10.5)', 1],
      ['SIGN(0)', 0],
      ['SIGN(-5.4)', -1],
      ['SIGN(-3)', -1],
      ['SIGN(Z1)', 0],
      ['SIGN(Z3)', 1],
      ['SIGN(1E-300)', 1],
      ['SIGN(Z4)', '#VALUE!'],
    ]);
  });
});

describe('arithmetic family: controls and limits', () => {
  test('argument counts, extension names and the first set stay as the table gives them', () => {
    expect(value('ACOS()')).toBe('function-not-calculated ACOS');
    expect(value('ACOS(1,2)')).toBe('function-not-calculated ACOS');
    expect(value('PI(1)')).toBe('function-not-calculated PI');
    expect(value('LOG(1,2,3)')).toBe('function-not-calculated LOG');
    // Extension names have no subclause, and this family does not calculate them.
    expect(value('COT(1)')).toBe('function-not-calculated COT');
    expect(value('SEC(1)')).toBe('function-not-calculated SEC');
    // ABS and ROUND come from the first set.
    expect(value('ABS(-2)')).toBe('2');
    expect(value('ROUND(2.675,2)')).toBe('2.68');
  });

  test('an unsupported argument wins over an error, and the leftmost error over a later one', () => {
    const cells = { ...PROBES, A1: { f: 'B1' } };
    expect(run('ATAN2(Z5,A1)', { cells }).value).toBe('input-not-calculated A1');
    expect(value('ATAN2(1/0,Z5)')).toBe('#DIV/0!');
    expect(value('ATAN2(Z5,1/0)')).toBe('#N/A');
    expect(value('POWER("x",1/0)')).toBe('#DIV/0!');
    expect(value('POWER("x",2)')).toBe('#VALUE!');
  });

  test('each node, and each code unit of a text argument, counts one step; a cap stops the run', () => {
    // The call, its argument node, and the two code units of "16".
    expect(run('SQRT("16")')).toMatchObject({ value: '4', steps: 4 });
    expect(run('SQRT("16")', { limits: { maxRunSteps: 3 } }).value).toBe('limit');
    expect(run('ATAN2(1,2)').steps).toBe(3);
  });
});
