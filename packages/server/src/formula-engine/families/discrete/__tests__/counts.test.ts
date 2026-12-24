/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// HYPGEOMDIST (ECMA-376 Part 1, 18.17.7.146), NEGBINOMDIST (18.17.7.225) and POISSON
// (18.17.7.254). Each expected number is exact, or comes from exact fractions or 60-digit
// decimals.
import { describe, expect, test } from 'bun:test';
import { calc, near, value } from './harness';

const E1 = 0.36787944117144233;

describe('HYPGEOMDIST (18.17.7.146)', () => {
  test('the example of the subclause and small cases', () => {
    // C(8,1) C(12,3) / C(20,4) = 1760 / 4845.
    near('HYPGEOMDIST(1,4,8,20)', 1760 / 4845, 1e-15);
    expect(value('HYPGEOMDIST(1,2,2,4)')).toBe(String(4 / 6));
    expect(value('HYPGEOMDIST(0,2,2,4)')).toBe(String(1 / 6));
    expect(value('HYPGEOMDIST(2,2,4,4)')).toBe('1');
    expect(value('HYPGEOMDIST(1.9,4.9,8.9,20.9)')).toBe(value('HYPGEOMDIST(1,4,8,20)'));
  });

  test('large populations', () => {
    // C(5000,500)² / C(10000,1000).
    near('HYPGEOMDIST(500,1000,5000,10000)', 0.026589429961294035, 1e-12);
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('HYPGEOMDIST(3,2,2,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(-1,2,2,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,5,2,4)')).toBe('#NUM!');
    // x below n − N + M = 2.
    expect(value('HYPGEOMDIST(1,2,2,2)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(0,0,2,4)')).toBe('#NUM!');
    // Population-successes 0 is #NUM!, as the subclause states, though the mass of x = 0 is 1.
    expect(value('HYPGEOMDIST(0,2,0,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(0,2,5,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(0,0,0,0)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    expect(value('HYPGEOMDIST(Z1,2,2,4)')).toBe(String(1 / 6));
    expect(value('HYPGEOMDIST(Z2,2,2,4)')).toBe(String(4 / 6));
    expect(value('HYPGEOMDIST(Z3,2,2,4)')).toBe(String(1 / 6));
    expect(value('HYPGEOMDIST(Y1:Y3,2,2,4)')).toBe(String(1 / 6));
    expect(value('HYPGEOMDIST(Z4,2,2,4)')).toBe('#VALUE!');
    expect(value('HYPGEOMDIST(Z5,2,2,4)')).toBe('#N/A');
    expect(value('HYPGEOMDIST(1,Z1,2,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,Z2,2,4)')).toBe('0.5');
    expect(value('HYPGEOMDIST(1,2,Z1,4)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,2,Z2,4)')).toBe('0.5');
    expect(value('HYPGEOMDIST(1,2,2,Z1)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,2,2,Z2)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,2,2,Z3)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,2,2,Y1:Y3)')).toBe('#NUM!');
    expect(value('HYPGEOMDIST(1,2,2)')).toBe('function-not-calculated HYPGEOMDIST');
  });
});

describe('NEGBINOMDIST (18.17.7.225)', () => {
  test('the example of the subclause and small cases', () => {
    // C(15, 9) / 2¹⁶ = 5005 / 65536.
    expect(value('NEGBINOMDIST(6,10,0.5)')).toBe('0.0763702392578125');
    expect(value('NEGBINOMDIST(0,1,0.5)')).toBe('0.5');
    expect(value('NEGBINOMDIST(1,1,0.5)')).toBe('0.25');
    expect(value('NEGBINOMDIST(6.9,10.9,0.5)')).toBe('0.0763702392578125');
    near('NEGBINOMDIST(1000,1000,0.5)', 0.00891950557292716, 1e-12);
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('NEGBINOMDIST(-1,1,0.5)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,0,0.5)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,0)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,1)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,1.5)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    expect(value('NEGBINOMDIST(Z1,1,0.5)')).toBe('0.5');
    expect(value('NEGBINOMDIST(Z2,1,0.5)')).toBe('0.25');
    expect(value('NEGBINOMDIST(Z3,1,0.5)')).toBe('0.125');
    expect(value('NEGBINOMDIST(Y1:Y3,1,0.5)')).toBe('0.125');
    expect(value('NEGBINOMDIST(Z4,1,0.5)')).toBe('#VALUE!');
    expect(value('NEGBINOMDIST(Z5,1,0.5)')).toBe('#N/A');
    expect(value('NEGBINOMDIST(0,Z1,0.5)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,Z2,0.5)')).toBe('0.5');
    expect(value('NEGBINOMDIST(0,Z3,0.5)')).toBe('0.25');
    expect(value('NEGBINOMDIST(0,1,Z1)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,Z2)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,Z3)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,Y1:Y3)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0,1,0.5,1)')).toBe('function-not-calculated NEGBINOMDIST');
  });
});

describe('POISSON (18.17.7.254)', () => {
  test('the examples of the subclause and small cases', () => {
    // e^(−5) (1 + 5 + 25/2) and e^(−5) · 25/2.
    near('POISSON(2,5,TRUE)', 0.12465201948308115, 1e-15);
    near('POISSON(2,5,FALSE)', 0.084224337488568335, 1e-15);
    near('POISSON(0,1,FALSE)', E1, 1e-16);
    near('POISSON(0,2,TRUE)', 0.1353352832366127, 1e-16);
    near('POISSON(3,0.5,FALSE)', 0.012636055410679864, 1e-15);
    near('POISSON(3,0.5,TRUE)', 0.9982483774437092, 1e-15);
    near('POISSON(2.9,5,FALSE)', 0.084224337488568335, 1e-15);
  });

  test('large means and counts', () => {
    near('POISSON(1000,1000,FALSE)', 0.012614611348721499, 1e-13);
    near('POISSON(1000,1000,TRUE)', 0.50840936716850604, 1e-13);
    expect(value('POISSON(10,1E-300,TRUE)')).toBe('1');
    expect(value('POISSON(0,800,FALSE)')).toBe('0');
    expect(value('POISSON(1E16,1,FALSE)')).toBe('0');
    expect(value('POISSON(1E16,1,TRUE)')).toBe('function-not-calculated POISSON');
  });

  test('each condition of the subclause is #NUM!', () => {
    expect(value('POISSON(-1,1,FALSE)')).toBe('#NUM!');
    expect(value('POISSON(0,0,FALSE)')).toBe('#NUM!');
    expect(value('POISSON(0,-1,TRUE)')).toBe('#NUM!');
  });

  test('coercions, references and errors', () => {
    near('POISSON(Z1,1,FALSE)', E1, 1e-16);
    near('POISSON(Z2,1,FALSE)', E1, 1e-16);
    near('POISSON(Z3,1,FALSE)', 0.18393972058572117, 1e-16);
    near('POISSON(Y1:Y3,1,FALSE)', 0.18393972058572117, 1e-16);
    expect(value('POISSON(Z4,1,FALSE)')).toBe('#VALUE!');
    expect(value('POISSON(Z5,1,FALSE)')).toBe('#N/A');
    expect(value('POISSON(0,Z1,FALSE)')).toBe('#NUM!');
    near('POISSON(0,Z2,FALSE)', E1, 1e-16);
    near('POISSON(0,Z3,FALSE)', 0.1353352832366127, 1e-16);
    near('POISSON(0,1,Z1)', E1, 1e-16);
    near('POISSON(0,1,Z2)', E1, 1e-16);
    near('POISSON(0,1,Y1:Y3)', E1, 1e-16);
    expect(value('POISSON(0,1,Z3)')).toBe('text-conversion');
    expect(value('POISSON(0,1,Z5)')).toBe('#N/A');
    expect(calc('POISSON(0,G1,TRUE)').value).toStartWith('input-not-calculated');
  });
});

describe('a count that is not a definite integer', () => {
  test('refuses each call, as 0.57*100 is 56.99999999999999 and 57 at 15 digits', () => {
    for (const [name, args] of [
      ['HYPGEOMDIST', '1,4,8,0.57*100'],
      ['NEGBINOMDIST', '0.57*100,10,0.5'],
      ['POISSON', '0.57*100,50,FALSE'],
      ['CRITBINOM', '0.57*100,0.5,0.5'],
    ] as const)
      expect(value(`${name}(${args})`)).toBe(`function-not-calculated ${name}`);
    // A stated error does not depend on the count.
    expect(value('POISSON(0.57*100,0,FALSE)')).toBe('#NUM!');
    expect(value('NEGBINOMDIST(0.57*100,10,1)')).toBe('#NUM!');
  });
});
