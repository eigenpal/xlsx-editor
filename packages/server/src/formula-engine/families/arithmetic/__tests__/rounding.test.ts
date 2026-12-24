/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The rounding and division calls of the arithmetic family. Each expected value is a literal: an
// example of the cited subclause, the rule that the subclause states, or a reading that the
// header of `rounding.ts` names.
import { describe, expect, test } from 'bun:test';
import { check, run, value } from './eval';

describe('arithmetic family: rounding at digits', () => {
  test('TRUNC: omitted and empty digits, fractions of digits and negative digits', () => {
    check([
      ['TRUNC(PI())', 3],
      ['TRUNC(PI(),1)', 3.1],
      ['TRUNC(PI(),3)', 3.141],
      ['TRUNC(PI(),5)', 3.14159],
      ['TRUNC(8.9,0)', 8],
      ['TRUNC(8.9)', 8],
      ['TRUNC(8.9,)', 8],
      ['TRUNC(Z2,0)', 1],
      ['TRUNC(Z3,0)', 2],
      ['TRUNC(8.9,Z2)', 8.9],
      ['TRUNC(8.9,Z3)', 8.9],
      ['TRUNC(8.9,Y1:Y3)', 8.9],
      ['TRUNC(-8.9)', -8],
      ['TRUNC(3.14159,2)', 3.14],
      ['TRUNC(314.5,-2)', 300],
      ['TRUNC(1.55,1.9)', 1.5],
      ['TRUNC(Z4,0)', '#VALUE!'],
      ['TRUNC(8.9,Z5)', '#N/A'],
    ]);
  });

  test('ROUNDDOWN and ROUNDUP: the examples of 18.17.7.279 and 18.17.7.280', () => {
    check([
      ['ROUNDDOWN(3.2,0)', 3],
      ['ROUNDDOWN(76.9,0)', 76],
      ['ROUNDDOWN(3.14159,3)', 3.141],
      ['ROUNDDOWN(-3.14159,1)', -3.1],
      ['ROUNDDOWN(31415.92654,-2)', 31400],
      ['ROUNDDOWN(3.14159,2)', 3.14],
      ['ROUNDDOWN(Z1,2)', 0],
      ['ROUNDDOWN(3.14159,Z1)', 3],
      ['ROUNDDOWN(3.14159,Z2)', 3.1],
      ['ROUNDDOWN(3.14159,Y1:Y3)', 3.14],
      ['ROUNDDOWN(2.675,2.9)', 2.67],
      ['ROUNDDOWN(1,-400)', 0],
      // The examples of 18.17.7.280 print the name ROUNDDOWN; their values are those of ROUNDUP.
      ['ROUNDUP(3.2,0)', 4],
      ['ROUNDUP(76.9,0)', 77],
      ['ROUNDUP(3.14159,3)', 3.142],
      ['ROUNDUP(-3.14159,1)', -3.2],
      ['ROUNDUP(31415.92654,-2)', 31500],
      ['ROUNDUP(3.14159,2)', 3.15],
      ['ROUNDUP(3.14159,Z1)', 4],
      ['ROUNDUP(3.14159,Z2)', 3.2],
      ['ROUNDUP(-3.14159,2)', -3.15],
      ['ROUNDUP(2.675,2.9)', 2.68],
      ['ROUNDUP(3.2,-3)', 1000],
      // A value with no digit past the place stays as it is.
      ['ROUNDUP(3.14,2)', 3.14],
      ['ROUNDUP(-2,0)', -2],
      ['ROUNDUP(31400,-2)', 31400],
      ['ROUNDUP(1,-400)', '#NUM!'],
      ['ROUNDUP(Z4,2)', '#VALUE!'],
    ]);
  });
});

describe('arithmetic family: rounding to a multiple', () => {
  test('CEILING: examples, a negative x with a positive significance, and a zero significance', () => {
    check([
      ['CEILING(2.5,1)', 3],
      ['CEILING(-2.5,-2)', -4],
      ['CEILING(1.5,0.1)', 1.5],
      ['CEILING(0.234,0.01)', 0.24],
      ['CEILING(Z1,1)', 0],
      ['CEILING(Z2,1)', 1],
      ['CEILING(Z3,1)', 2],
      ['CEILING(Y1:Y3,1)', 2],
      ['CEILING(2.5,Z1)', 'function-not-calculated CEILING'],
      ['CEILING(2.5,Z2)', 3],
      ['CEILING(2.5,Z3)', 4],
      ['CEILING(2.5,Y1:Y3)', 4],
      ['CEILING(-2.5,2)', -2],
      // 18.17.7.33 does not state a zero significance.
      ['CEILING(2.5,0)', 'function-not-calculated CEILING'],
      ['CEILING(0,1)', 0],
      ['CEILING(-0.5,1)', 0],
      // 18.17.7.33: a positive x with a negative significance is #NUM!.
      ['CEILING(2.5,-2)', '#NUM!'],
      ['CEILING(Z4,1)', '#VALUE!'],
      ['CEILING(Z5,1)', '#N/A'],
    ]);
  });

  test('ECMA.CEILING: the examples and the zero rule of 18.17.7.104', () => {
    check([
      ['ECMA.CEILING(4.3,2)', 6],
      ['ECMA.CEILING(4.3,-2)', '#NUM!'],
      ['ECMA.CEILING(-4.3,2)', -4],
      ['ECMA.CEILING(-4.3,-2)', -6],
      ['ECMA.CEILING(0,2)', 0],
      ['ECMA.CEILING(4.3,0)', 0],
      ['ECMA.CEILING(Z4,2)', '#VALUE!'],
    ]);
  });

  test('FLOOR: examples, different signs, and a zero significance', () => {
    check([
      ['FLOOR(2.5,1)', 2],
      ['FLOOR(-2.5,-2)', -2],
      ['FLOOR(1.5,0.1)', 1.5],
      ['FLOOR(0.234,0.01)', 0.23],
      ['FLOOR(Z1,1)', 0],
      ['FLOOR(Z2,1)', 1],
      ['FLOOR(Z3,1)', 2],
      ['FLOOR(Y1:Y3,1)', 2],
      ['FLOOR(2.5,Z2)', 2],
      ['FLOOR(2.5,Z3)', 2],
      ['FLOOR(0,1)', 0],
      // 18.17.7.125: different signs are #NUM!.
      ['FLOOR(-2.5,2)', '#NUM!'],
      ['FLOOR(2.5,-2)', '#NUM!'],
      ['FLOOR(-0.5,1)', '#NUM!'],
      // 18.17.7.125 does not state a zero significance.
      ['FLOOR(2.5,0)', 'function-not-calculated FLOOR'],
      ['FLOOR(2.5,Z1)', 'function-not-calculated FLOOR'],
      ['FLOOR(0,0)', 'function-not-calculated FLOOR'],
      ['FLOOR(Z4,1)', '#VALUE!'],
    ]);
  });

  test('ISO.CEILING: examples, omitted and empty significance, and zero', () => {
    check([
      ['ISO.CEILING(4.3)', 5],
      ['ISO.CEILING(-4.3)', -4],
      ['ISO.CEILING(4.3, 2)', 6],
      ['ISO.CEILING(4.3,-2)', 6],
      ['ISO.CEILING(-4.3,2)', -4],
      ['ISO.CEILING(-4.3,-2)', -4],
      ['ISO.CEILING(2.5,1)', 3],
      ['ISO.CEILING(2.5)', 3],
      ['ISO.CEILING(2.5,)', 3],
      ['ISO.CEILING(Z1,1)', 0],
      ['ISO.CEILING(Z2,1)', 1],
      ['ISO.CEILING(Z3,1)', 2],
      ['ISO.CEILING(2.5,Z1)', 0],
      ['ISO.CEILING(2.5,Z2)', 3],
      ['ISO.CEILING(2.5,Z3)', 4],
      ['ISO.CEILING(2.5,Y1:Y3)', 4],
      ['ISO.CEILING(-2.5,2)', -2],
      ['ISO.CEILING(2.5,-2)', 4],
      ['ISO.CEILING(2.5,0)', 0],
      ['ISO.CEILING(-2.5)', -2],
      ['ISO.CEILING(Z4,1)', '#VALUE!'],
    ]);
  });

  test('MROUND: examples, half away from zero, different signs and a zero multiple', () => {
    check([
      ['MROUND(10,3)', 9],
      ['MROUND(-10,-3)', -9],
      ['MROUND(1.3,0.2)', 1.4],
      ['MROUND(Z1,3)', 0],
      ['MROUND(Z2,3)', 0],
      ['MROUND(Z3,3)', 3],
      ['MROUND(Y1:Y3,3)', 3],
      ['MROUND(10,Z1)', 'function-not-calculated MROUND'],
      ['MROUND(10,Z2)', 10],
      ['MROUND(10,Z3)', 10],
      ['MROUND(1.5,1)', 2],
      ['MROUND(2.5,1)', 3],
      // 18.17.7.221 does not state a zero multiple.
      ['MROUND(10,0)', 'function-not-calculated MROUND'],
      ['MROUND(0,0)', 'function-not-calculated MROUND'],
      // 18.17.7.221: different signs are #NUM!.
      ['MROUND(-10,3)', '#NUM!'],
      ['MROUND(Z4,3)', '#VALUE!'],
    ]);
  });

  test('INT, EVEN and ODD', () => {
    check([
      ['INT(8.9)', 8],
      ['INT(-8.9)', -9],
      ['INT(Z2)', 1],
      ['INT(Z3)', 2],
      ['INT(Y1:Y3)', 2],
      ['INT(-0.5)', -1],
      ['INT(0)', 0],
      ['INT(Z4)', '#VALUE!'],
      ['EVEN(1.5)', 2],
      ['EVEN(3)', 4],
      ['EVEN(2)', 2],
      ['EVEN(-1)', -2],
      ['EVEN(Z1)', 0],
      ['EVEN(Z2)', 2],
      ['EVEN(Z3)', 2],
      ['EVEN(-1.5)', -2],
      ['EVEN(0)', 0],
      ['EVEN(-0.1)', -2],
      ['ODD(1.5)', 3],
      ['ODD(3)', 3],
      ['ODD(2)', 3],
      ['ODD(-1)', -1],
      ['ODD(-2)', -3],
      ['ODD(Z1)', 1],
      ['ODD(Z2)', 1],
      ['ODD(Z3)', 3],
      ['ODD(-1.5)', -3],
      ['ODD(0)', 1],
      ['ODD(-0.1)', -1],
      ['ODD(9007199254740992)', 'function-not-calculated ODD'],
      ['ODD(Z5)', '#N/A'],
    ]);
  });
});

describe('arithmetic family: division calls', () => {
  test('MOD and QUOTIENT: signs, fractions and a zero divisor', () => {
    check([
      ['MOD(3,2)', 1],
      ['MOD(-3,2)', 1],
      ['MOD(3,-2)', -1],
      ['MOD(-3,-2)', -1],
      ['MOD(Z1,2)', 0],
      ['MOD(Z2,2)', 1],
      ['MOD(Z3,2)', 0],
      ['MOD(Y1:Y3,2)', 0],
      ['MOD(3,Z2)', 0],
      ['MOD(3,Z3)', 1],
      ['MOD(3.5,-2)', -0.5],
      ['MOD(-0.5,1)', 0.5],
      ['MOD(0,5)', 0],
      ['MOD(3,0)', '#DIV/0!'],
      ['MOD(3,Z1)', '#DIV/0!'],
      ['MOD(1E+300,3)', 'function-not-calculated MOD'],
      ['QUOTIENT(5,2)', 2],
      ['QUOTIENT(4.5,3.1)', 1],
      ['QUOTIENT(-10,3)', -3],
      ['QUOTIENT(Z1,2)', 0],
      ['QUOTIENT(Z2,2)', 0],
      ['QUOTIENT(Z3,2)', 1],
      ['QUOTIENT(5,Z2)', 5],
      ['QUOTIENT(5,Z3)', 2],
      ['QUOTIENT(5,Y1:Y3)', 2],
      ['QUOTIENT(10,-3)', -3],
      // 18.17.3: a division by zero is #DIV/0!.
      ['QUOTIENT(5,0)', '#DIV/0!'],
      ['QUOTIENT(5,Z1)', '#DIV/0!'],
      ['QUOTIENT(Z4,2)', '#VALUE!'],
    ]);
  });

  test('MOD: the decimal remainder has the sign of y and a magnitude below y', () => {
    check([
      ['MOD(0.35,0.01)', 0],
      ['MOD(0.59,0.01)', 0],
      ['MOD(-0.35,0.01)', 0],
      ['MOD(0.35,-0.01)', 0],
      ['MOD(-0.35,-0.01)', 0],
      ['MOD(0.6,0.2)', 0],
      ['MOD(1,0.1)', 0],
      ['MOD(0.357,0.01)', 0.007],
      ['MOD(-0.357,0.01)', 0.003],
      ['MOD(0.357,-0.01)', -0.003],
      ['MOD(-0.357,-0.01)', -0.007],
      ['MOD(123456789012.345,0.01)', 0.005],
      ['MOD(1E-300,1E300)', 1e-300],
      ['MOD(4503599627370495,0.5)', 0],
      ['MOD(9007199254740991,2.5)', 1],
      // 2^60 is 1152921504606846976, and 3^40 as a double is 12157665459056928768.
      ['MOD(2^60,1000003)', 709420],
      ['MOD(2^60,-1000003)', -290583],
      ['MOD(3^40,1000000)', 928768],
      ['MOD(2^60,2^59+2^8)', 576460752303423232],
    ]);
  });

  test('MOD: each remainder of a two-decimal amount is exact in both signs', () => {
    // The expected value is the remainder of the integers of hundredths.
    const wrong: string[] = [];
    for (let cents = 1; cents <= 400; cents += 3)
      for (const step of [1, 5, 7, 10, 25, 30])
        for (const [a, b] of [
          [cents, step],
          [-cents, step],
          [cents, -step],
          [-cents, -step],
        ] as const) {
          const rest = ((a % b) + b) % b;
          const text = `MOD(${a / 100},${b / 100})`;
          if (Number(value(text)) !== (rest === 0 ? 0 : rest / 100)) wrong.push(text);
        }
    expect(wrong).toEqual([]);
  });

  test('MOD, QUOTIENT and INT refuse an operand whose readings disagree', () => {
    check([
      ['MOD(0.1+0.2,0.1)', 'function-not-calculated MOD'],
      ['MOD(4.35*100,1)', 'function-not-calculated MOD'],
      ['MOD(1,1/3)', 'function-not-calculated MOD'],
      // Away from a multiple, the readings agree at the precision of x.
      ['MOD(0.1+0.2,0.25)', 0.05000000000000004],
      ['MOD(0.1+0.2,1)', 0.30000000000000004],
      // 10^23 is no double: its decimal and its double name different integers.
      ['MOD(1E23,1E8)', 'function-not-calculated MOD'],
      // No double lies between this remainder and the divisor.
      ['MOD(-1E-20,1)', 'function-not-calculated MOD'],
      ['MOD(1E-20,-1)', 'function-not-calculated MOD'],
      ['QUOTIENT(4.35*100,1)', 'function-not-calculated QUOTIENT'],
      ['INT(4.35*100)', 'function-not-calculated INT'],
      ['INT(-(0.1+0.2)*10)', 'function-not-calculated INT'],
      ['EVEN((0.1+0.2)*20)', 'function-not-calculated EVEN'],
      ['ODD((0.1+0.2)*10)', 'function-not-calculated ODD'],
      ['INT(0.1+0.2)', 0],
      ['INT((0.1+0.2)*10)', 3],
      ['QUOTIENT(0.1+0.2,0.1)', 3],
    ]);
  });

  test('QUOTIENT: the integer portion of the exact decimal quotient', () => {
    check([
      ['QUOTIENT(0.6,0.2)', 3],
      ['QUOTIENT(-0.6,0.2)', -3],
      ['QUOTIENT(0.6,-0.2)', -3],
      ['QUOTIENT(0.35,0.01)', 35],
      ['QUOTIENT(0.59,0.1)', 5],
      ['QUOTIENT(0.1,0.2)', 0],
      ['QUOTIENT(9007199254740991,2)', 4503599627370495],
      ['QUOTIENT(1E300,1E-300)', '#NUM!'],
    ]);
  });

  test('a multiple of the step stays, and a step below the 15th digit is refused', () => {
    check([
      ['FLOOR(1234567890123457,0.5)', 1234567890123457],
      ['CEILING(1234567890123457,0.5)', 1234567890123457],
      ['FLOOR(-1234567890123457,-0.5)', -1234567890123457],
      ['ROUNDDOWN(123456789012345.67,0)', 'function-not-calculated ROUNDDOWN'],
      ['FLOOR(123456789012345.67,1)', 'function-not-calculated FLOOR'],
      ['MROUND(123456789012345.48,1)', 'function-not-calculated MROUND'],
      // Both readings round to the same multiple.
      ['ROUNDUP(123456789012345.67,0)', 123456789012346],
      ['TRUNC(PI(),14)', 3.14159265358979],
      ['TRUNC(PI(),15)', 3.141592653589793],
      ['ROUNDDOWN(2^60,-3)', 1152921504606846000],
      ['ROUNDUP(2^60,-3)', 1152921504606847000],
    ]);
  });

  test('each rounding refuses a number whose two readings select different multiples', () => {
    check([
      // 4.35*100 is 434.99999999999994, and 1.1*3 is 3.3000000000000003.
      ['ROUNDDOWN(4.35*100,0)', 'function-not-calculated ROUNDDOWN'],
      ['TRUNC(4.35*100)', 'function-not-calculated TRUNC'],
      ['TRUNC(-4.35*100)', 'function-not-calculated TRUNC'],
      ['FLOOR(4.35*100,1)', 'function-not-calculated FLOOR'],
      ['FLOOR(-4.35*100,-1)', 'function-not-calculated FLOOR'],
      ['ROUNDUP(1.1*3,1)', 'function-not-calculated ROUNDUP'],
      ['CEILING(1.1*3,0.1)', 'function-not-calculated CEILING'],
      ['ECMA.CEILING(1.1*3,0.1)', 'function-not-calculated ECMA.CEILING'],
      ['ISO.CEILING(1.1*3,0.1)', 'function-not-calculated ISO.CEILING'],
      ['ISO.CEILING(-4.35*100)', 'function-not-calculated ISO.CEILING'],
      ['MROUND(4.35*100,290)', 'function-not-calculated MROUND'],
      // The rounding of the operand does not reach a place where the result changes.
      ['ROUNDUP(4.35*100,0)', 435],
      ['ROUNDDOWN(1.1*3,1)', 3.3],
      ['CEILING(4.35*100,1)', 435],
      ['FLOOR(1.1*3,0.1)', 3.3],
      ['MROUND(4.35*100,7)', 434],
      ['ROUNDDOWN(4.35*100,-1)', 430],
      // The digits argument (0.7+0.1)*10-5 is 2.999999999999999.
      ['ROUNDDOWN(1.23456,(0.7+0.1)*10-5)', 'function-not-calculated ROUNDDOWN'],
      ['TRUNC(1.23456,(0.7+0.1)*10-5)', 'function-not-calculated TRUNC'],
      ['ROUNDUP(1.23456,2.9)', 1.24],
    ]);
  });

  test('a step or a divisor with no short decimal is refused near a multiple', () => {
    check([
      // Three times the double 5/3 is above 5 in both readings, although 5 divided by 5/3 is 3.
      ['QUOTIENT(5,5/3)', 'function-not-calculated QUOTIENT'],
      ['FLOOR(5,5/3)', 'function-not-calculated FLOOR'],
      ['MOD(5,5/3)', 'function-not-calculated MOD'],
      // Three times 2/3 is below 2 in the shortest decimal and above 2 at 15 digits.
      ['QUOTIENT(2,2/3)', 'function-not-calculated QUOTIENT'],
      ['MOD(2,2/3)', 'function-not-calculated MOD'],
      // The 15-digit reading of this divisor is 1.
      ['QUOTIENT(9,1.000000000000004)', 'function-not-calculated QUOTIENT'],
      ['MOD(9,1.000000000000004)', 'function-not-calculated MOD'],
      ['QUOTIENT(6,5/3)', 3],
      // Equal operands have the quotient 1 in each reading.
      ['QUOTIENT(0.1+0.2,0.1+0.2)', 1],
      ['MOD(0.1+0.2,0.1+0.2)', 0],
      ['FLOOR(0.1+0.2,0.1+0.2)', 0.30000000000000004],
    ]);
  });

  test('the truncating calls never give two results for one amount', () => {
    // a/100*100 is the integer a, or a double next to it. A published result must be a.
    const refused = new Set<string>();
    const wrong: string[] = [];
    for (let cents = 1; cents <= 9999; cents += 37) {
      const x = `${cents / 100}*100`;
      const calls: readonly (readonly [string, string])[] = [
        [`TRUNC(${x})`, `${cents}`],
        [`ROUNDDOWN(${x},0)`, `${cents}`],
        [`FLOOR(${x},1)`, `${cents}`],
        [`INT(${x})`, `${cents}`],
        [`QUOTIENT(${x},1)`, `${cents}`],
        [`COMBIN(${x},1)`, `${cents}`],
        [`GCD(${x})`, `${cents}`],
        [`LCM(${x})`, `${cents}`],
      ];
      const shown = calls.map(([text]) => value(text));
      const open = shown.map((v) => v.startsWith('function-not-calculated'));
      if (open.some((o) => o !== open[0])) wrong.push(`${x}: ${shown.join(' ')}`);
      if (open[0]) refused.add(x);
      else calls.forEach(([text, want], i) => shown[i] !== want && wrong.push(text));
    }
    expect(wrong).toEqual([]);
    // Some amounts of this list have two readings, and most have one.
    expect(refused.size).toBeGreaterThan(0);
    expect(refused.size).toBeLessThan(30);
  });

  test('the work of a rounding does not depend on its digits argument', () => {
    const small = run('ROUNDUP(3.2,1)').steps;
    expect(run('ROUNDUP(3.2,1E+300)').steps).toBe(small);
    expect(run('ROUNDUP(3.2,-1E+300)').value).toBe('#NUM!');
    expect(value('TRUNC(3.2,1E+300)')).toBe('3.2');
  });
});
