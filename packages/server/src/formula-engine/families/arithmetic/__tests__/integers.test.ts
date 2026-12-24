/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The integer calls of the arithmetic family. Each expected value is a literal: an example of the
// cited subclause, an integer that the definition gives, or a reading that `integers.ts` names.
import { describe, expect, test } from 'bun:test';
import { check, PROBES, run, value } from './eval';

describe('arithmetic family: factorials and combinations', () => {
  test('FACT and FACTDOUBLE: truncation, negative values and results too large', () => {
    check([
      ['FACT(5)', 120],
      ['FACT(3.5)', 6],
      ['FACT(0)', 1],
      ['FACT(Z1)', 1],
      ['FACT(Z2)', 1],
      ['FACT(Z3)', 2],
      ['FACT(Y1:Y3)', 2],
      ['FACT(3.9)', 6],
      // 170! = 7.2574156153079989673967282111292631147169916812964513765435...E+306
      ['FACT(170)', 7.257415615308e306, 15],
      // 18.17.7.115: a negative x, and a result too large, are #NUM!.
      ['FACT(-1)', '#NUM!'],
      ['FACT(-0.5)', '#NUM!'],
      ['FACT(171)', '#NUM!'],
      ['FACT(Z4)', '#VALUE!'],
      ['FACT(Z5)', '#N/A'],
      ['FACTDOUBLE(5)', 15],
      ['FACTDOUBLE(3.5)', 3],
      ['FACTDOUBLE(0)', 1],
      ['FACTDOUBLE(Z1)', 1],
      ['FACTDOUBLE(Z2)', 1],
      ['FACTDOUBLE(Z3)', 2],
      ['FACTDOUBLE(6)', 48],
      ['FACTDOUBLE(-2)', '#NUM!'],
      ['FACTDOUBLE(-1)', '#NUM!'],
      ['FACTDOUBLE(401)', '#NUM!'],
      ['FACTDOUBLE(Z4)', '#VALUE!'],
    ]);
  });

  test('COMBIN: examples, truncation, and #NUM! for negative values or more chosen than total', () => {
    check([
      ['COMBIN(8,2)', 28],
      ['COMBIN(10,4)', 210],
      ['COMBIN(6,5)', 6],
      ['COMBIN(Z3,2)', 1],
      ['COMBIN(Y1:Y3,2)', 1],
      ['COMBIN(8,Z1)', 1],
      ['COMBIN(8,Z2)', 8],
      ['COMBIN(8,Z3)', 28],
      ['COMBIN(8,Y1:Y3)', 28],
      ['COMBIN(8,0)', 1],
      ['COMBIN(8.9,2.9)', 28],
      ['COMBIN(0,0)', 1],
      ['COMBIN(60,30)', 118264581564861424],
      ['COMBIN(1E+300,1)', 1e300],
      // 18.17.7.44: number < 0, number-chosen < 0 and number < number-chosen are #NUM!.
      ['COMBIN(Z1,2)', '#NUM!'],
      ['COMBIN(Z2,2)', '#NUM!'],
      ['COMBIN(2,8)', '#NUM!'],
      ['COMBIN(-1,0)', '#NUM!'],
      ['COMBIN(2000,1000)', '#NUM!'],
      ['COMBIN(Z4,2)', '#VALUE!'],
      ['COMBIN(8,Z5)', '#N/A'],
    ]);
  });

  test('a truncation with two readings is refused', () => {
    check([
      // 4.35*100 is 434.99999999999994, and (0.7+0.1)*10 is 7.999999999999999.
      ['COMBIN(4.35*100,1)', 'function-not-calculated COMBIN'],
      ['COMBIN(9,(0.7+0.1)*10)', 'function-not-calculated COMBIN'],
      ['FACT((0.7+0.1)*10)', 'function-not-calculated FACT'],
      ['FACTDOUBLE((0.7+0.1)*10)', 'function-not-calculated FACTDOUBLE'],
      ['GCD(4.35*100,5)', 'function-not-calculated GCD'],
      ['LCM(4.35*100,1)', 'function-not-calculated LCM'],
      // A negative argument is #NUM! for each reading of the other one.
      ['GCD(4.35*100,-1)', '#NUM!'],
      ['LCM(4.35*100,-1)', '#NUM!'],
      ['GCD(4.35*100,Z5)', '#N/A'],
      // (0.1+0.2)*10 is 3.0000000000000004: both readings have the integer part 3.
      ['FACT((0.1+0.2)*10)', 6],
      ['COMBIN(5,(0.1+0.2)*10)', 10],
      ['LCM((0.1+0.2)*10,2)', 6],
      ['FACT(3.9999)', 6],
    ]);
  });

  test('a product counts one step for each factor; a cap stops the run', () => {
    // The call node, the argument node, and the 5 factors of 5!.
    expect(run('FACT(5)')).toMatchObject({ value: '120', steps: 7 });
    // The call node, two argument nodes, and min(2, 6) = 2 factors.
    expect(run('COMBIN(8,2)').steps).toBe(5);
    expect(run('FACT(170)', { limits: { maxRunSteps: 100 } }).value).toBe('limit');
    // A binomial coefficient past the double range stops after at most 1025 factors.
    expect(run('COMBIN(1E+300,1E+150)').steps).toBeLessThanOrEqual(3 + 1025);
  });
});

describe('arithmetic family: lists of integers', () => {
  test('GCD: examples, references, truncation and negative values', () => {
    check([
      ['GCD(5)', 5],
      ['GCD(5,2)', 1],
      ['GCD(100,50,28)', 2],
      ['GCD(24.5,36.3)', 12],
      ['GCD(7,1)', 1],
      ['GCD(5,0)', 5],
      ['GCD(24,36)', 12],
      // A reference to one cell converts as one number; a reference of several cells is a list.
      ['GCD(Z1,36)', 36],
      ['GCD(Z2,36)', 1],
      ['GCD(Z3,36)', 2],
      ['GCD(Z4,36)', '#VALUE!'],
      ['GCD(Z5,36)', '#N/A'],
      ['GCD(Y1:Y3,36)', 1],
      ['GCD(24,Y1:Y3)', 1],
      ['GCD(0,0)', 0],
      ['GCD(A1:A5)', 1],
      ['GCD(24.9,36.9)', 12],
      ['GCD(A1:A5,B1:B5)', 1],
      ['GCD({12,18},"6")', 6],
      // 18.17.7.134: a negative argument is #NUM!, after the error arguments.
      ['GCD(-1,2)', '#NUM!'],
      ['GCD(-1,Z5)', '#N/A'],
      ['GCD({12,TRUE})', 'function-not-calculated GCD'],
      ['GCD(9007199254740992,2)', 'function-not-calculated GCD'],
    ]);
  });

  test('LCM: examples, zero, references and a result past 2^53', () => {
    check([
      ['LCM(5)', 5],
      ['LCM(5,2)', 10],
      ['LCM(24.99,36.45)', 72],
      ['LCM(24,36,15)', 360],
      ['LCM(24,36)', 72],
      // One empty cell is 0 or is skipped: the two readings give 0 and 36.
      ['LCM(Z1,36)', 'function-not-calculated LCM'],
      ['LCM(Z1,-1)', '#NUM!'],
      ['LCM(Z1:Z1,36)', 'function-not-calculated LCM'],
      ['LCM(Z2,36)', 36],
      ['LCM(Z3,36)', 36],
      ['LCM(24,Z3)', 24],
      ['LCM(Y1:Y3,36)', 36],
      ['LCM(0,5)', 0],
      ['LCM(A1:A5)', 315],
      ['LCM(Z4,36)', '#VALUE!'],
      ['LCM(-1,2)', '#NUM!'],
      ['LCM(9007199254740991,2)', 'function-not-calculated LCM'],
    ]);
  });

  test('MULTINOMIAL: examples, fractions, references and negative values', () => {
    check([
      ['MULTINOMIAL(2)', 1],
      ['MULTINOMIAL(2,3)', 10],
      ['MULTINOMIAL(2,3,4)', 1260],
      ['MULTINOMIAL(Z1,3)', 1],
      ['MULTINOMIAL(Z2,3)', 4],
      ['MULTINOMIAL(Z3,3)', 10],
      ['MULTINOMIAL(Y1:Y3,3)', 5040],
      ['MULTINOMIAL(2,Z1)', 1],
      ['MULTINOMIAL(2,Z2)', 3],
      ['MULTINOMIAL(2,Z3)', 6],
      ['MULTINOMIAL(2,Y1:Y3)', 1680],
      ['MULTINOMIAL(0)', 1],
      ['MULTINOMIAL(A1:A2)', 4],
      // 18.17.7.222 does not state a truncation. A negative argument is still #NUM!.
      ['MULTINOMIAL(2.9,1)', 'function-not-calculated MULTINOMIAL'],
      ['MULTINOMIAL(1.9,2.9)', 'function-not-calculated MULTINOMIAL'],
      ['MULTINOMIAL(1.5,-1)', '#NUM!'],
      ['MULTINOMIAL(-0.5,2)', '#NUM!'],
      ['MULTINOMIAL(1.5,Z5)', '#N/A'],
      ['MULTINOMIAL(1000,1000)', '#NUM!'],
      ['MULTINOMIAL(-1,2)', '#NUM!'],
      ['MULTINOMIAL(Z4,3)', '#VALUE!'],
      ['MULTINOMIAL(2,Z5)', '#N/A'],
    ]);
  });

  test('a list with no number is refused', () => {
    check([
      ['GCD(Z1)', 'function-not-calculated GCD'],
      ['GCD(B1:B5)', 'function-not-calculated GCD'],
      ['LCM(Z1)', 'function-not-calculated LCM'],
      ['LCM(X1:X2)', 'function-not-calculated LCM'],
      ['LCM(B1:B5)', 'function-not-calculated LCM'],
      ['LCM({"a"})', 'function-not-calculated LCM'],
      ['MULTINOMIAL(Z1)', 'function-not-calculated MULTINOMIAL'],
      ['MULTINOMIAL(B1:B5)', 'function-not-calculated MULTINOMIAL'],
      // One number is enough, and an error still wins.
      ['GCD(B1:B5,6)', 6],
      ['LCM(B1:B5,6)', 6],
      ['LCM(B1:B5,Z5)', '#N/A'],
    ]);
  });

  test('a list reads each existing cell once, and stops at an unsupported input', () => {
    // GCD reads the cells of A1:A5 as SUM does, and adds one step for each remainder of Euclid's
    // algorithm: 1 for gcd(0,1), then 2 each for gcd(1,3), gcd(1,5), gcd(1,7) and gcd(1,9).
    const gcd = run('GCD(A1:A5)');
    expect(gcd.value).toBe('1');
    expect(gcd.steps - run('SUM(A1:A5)').steps).toBe(9);
    // The call node, the number node, and the one remainder of gcd(0,1).
    expect(run('GCD(1)').steps).toBe(3);
    const cells = { ...PROBES, A3: { f: 'B1' } };
    expect(run('GCD(A1:A5,Z5)', { cells }).value).toBe('input-not-calculated A3');
    expect(value('GCD(Z5,A1:A5)')).toBe('#N/A');
  });
});
