/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The scalar calls of the normal family: NORMDIST (ECMA-376 Part 1, 18.17.7.229), NORMSDIST
// (18.17.7.231), NORMINV (18.17.7.230), NORMSINV (18.17.7.232), LOGNORMDIST (18.17.7.201), LOGINV
// (18.17.7.200) and CONFIDENCE (18.17.7.47).
//
// Tolerances: an example of ECMA-376 states 8 to 10 digits, so it is compared within half a unit
// of its last stated digit. Every other number is the formula of the subclause in 70-digit
// decimals: the series of the density of 18.17.7.231 near 0, its continued fraction in the tail,
// and Newton steps for an inverse. The family is within 10^-14 relative of it
// (`distribution.test.ts`), and the test allows 2×10^-14.
import { describe, expect, test } from 'bun:test';
import { near, value, within } from './normal-eval';

const EXACT = 2e-14;

const cases = (rows: readonly (readonly [string, string])[]) => {
  for (const [formula, want] of rows) expect([formula, value(formula)]).toEqual([formula, want]);
};

describe('the examples of each subclause', () => {
  test('NORMDIST and NORMSDIST', () => {
    within('NORMDIST(42,40,1.5,TRUE)', 0.90878878, 5e-9);
    within('NORMDIST(42,40,1.5,FALSE)', 0.10934005, 5e-9);
    within('NORMSDIST(1.333333)', 0.90878873, 5e-9);
    within('NORMSDIST(-1.5)', 0.0668072, 5e-9);
  });

  test('NORMINV and NORMSINV', () => {
    within('NORMINV(0.908789,40,1.5)', 42.00000201, 5e-9);
    within('NORMSINV(0.945)', 1.59819314, 5e-9);
    within('NORMSINV(0.13)', -1.12639113, 5e-9);
  });

  test('LOGNORMDIST, LOGINV and CONFIDENCE', () => {
    within('LOGNORMDIST(4,3.5,1.2)', 0.039083556, 5e-10);
    within('LOGINV(0.039084,3.5,1.2)', 4.000025219, 5e-10);
    within('CONFIDENCE(0.4,5,12)', 1.214775614, 5e-10);
    within('CONFIDENCE(0.75,9,7)', 1.083909234, 5e-10);
  });
});

describe('the formulas of the subclauses', () => {
  test('ordinary values', () => {
    cases([
      ['NORMDIST(3,3,2,TRUE)', '0.5'],
      ['NORMINV(0.5,3,2)', '3'],
      ['NORMSDIST(0)', '0.5'],
      ['NORMSINV(0.5)', '0'],
      ['LOGNORMDIST(1,0,1)', '0.5'],
      ['LOGINV(0.5,0,1)', '1'],
    ]);
    near('NORMDIST(42,40,1.5,TRUE)', 0.9087887802741321, EXACT);
    near('NORMDIST(42,40,1.5,FALSE)', 0.10934004978399575, EXACT);
    near('NORMSDIST(1.333333)', 0.9087887256040951, EXACT);
    near('NORMSDIST(-1.5)', 0.06680720126885807, EXACT);
    near('NORMINV(0.908789,40,1.5)', 42.00000200956616, EXACT);
    near('NORMSINV(0.945)', 1.5981931399228175, EXACT);
    near('NORMSINV(0.13)', -1.1263911290388007, EXACT);
    near('LOGNORMDIST(4,3.5,1.2)', 0.03908355570680047, EXACT);
    near('LOGINV(0.039084,3.5,1.2)', 4.000025218680635, EXACT);
    near('CONFIDENCE(0.05,2,4)', 1.9599639845400543, EXACT);
    near('CONFIDENCE(0.4,5,12)', 1.2147756143975672, EXACT);
    near('CONFIDENCE(0.75,9,7)', 1.0839092335271137, EXACT);
  });

  test('the probe cells: empty, TRUE, the text "2", the text "x", #N/A, and Y1:Y3', () => {
    near('NORMDIST(Z1,3,2,TRUE)', 0.06680720126885807, EXACT);
    near('NORMDIST(Z2,3,2,TRUE)', 0.15865525393145705, EXACT);
    near('NORMDIST(Z3,3,2,TRUE)', 0.3085375387259869, EXACT);
    near('NORMDIST(Y1:Y3,3,2,TRUE)', 0.3085375387259869, EXACT);
    near('NORMDIST(3,Z1,2,TRUE)', 0.9331927987311419, EXACT);
    near('NORMDIST(3,Z2,2,TRUE)', 0.8413447460685429, EXACT);
    near('NORMDIST(3,3,2,Z1)', 0.19947114020071635, EXACT);
    near('NORMSDIST(Z2)', 0.8413447460685429, EXACT);
    near('NORMSDIST(Z3)', 0.9772498680518208, EXACT);
    near('LOGNORMDIST(Z3,0,1)', 0.7558914042144173, EXACT);
    near('LOGNORMDIST(1,Z2,1)', 0.15865525393145705, EXACT);
    near('LOGNORMDIST(1,Y1:Y3,1)', 0.02275013194817921, EXACT);
    near('LOGINV(0.5,Z2,1)', 2.718281828459045, EXACT);
    near('LOGINV(0.5,Z3,1)', 7.38905609893065, EXACT);
    near('CONFIDENCE(0.05,Z2,4)', 0.9799819922700271, EXACT);
    near('CONFIDENCE(0.05,2,Z2)', 3.9199279690801085, EXACT);
    near('CONFIDENCE(0.05,2,Z3)', 2.771807648699356, EXACT);
    near('CONFIDENCE(0.05,2,Y1:Y3)', 2.771807648699356, EXACT);
    cases([
      ['NORMDIST(3,3,Z2,TRUE)', '0.5'],
      ['NORMDIST(3,3,Y1:Y3,TRUE)', '0.5'],
      ['NORMDIST(3,3,2,Z2)', '0.5'],
      ['NORMDIST(3,3,2,Y1:Y3)', '0.5'],
      ['NORMDIST(Z4,3,2,TRUE)', '#VALUE!'],
      ['NORMDIST(Z5,3,2,TRUE)', '#N/A'],
      ['NORMDIST(3,3,2,Z5)', '#N/A'],
      ['NORMSDIST(Z1)', '0.5'],
      ['NORMSDIST(Z4)', '#VALUE!'],
      ['NORMSINV(Z4)', '#VALUE!'],
      ['NORMSINV(Z5)', '#N/A'],
      ['NORMINV(0.5,Z1,2)', '0'],
      ['NORMINV(0.5,Z2,2)', '1'],
      ['NORMINV(0.5,Z3,2)', '2'],
      ['NORMINV(0.5,Y1:Y3,2)', '2'],
      ['NORMINV(0.5,3,Z2)', '3'],
      ['NORMINV(0.5,3,Z4)', '#VALUE!'],
      ['NORMINV(0.5,3,Z5)', '#N/A'],
      ['LOGNORMDIST(Z2,0,1)', '0.5'],
      ['LOGNORMDIST(1,Z1,1)', '0.5'],
      ['LOGNORMDIST(1,0,Z3)', '0.5'],
      ['LOGNORMDIST(Z4,0,1)', '#VALUE!'],
      ['LOGINV(0.5,Z1,1)', '1'],
      ['LOGINV(0.5,0,Y1:Y3)', '1'],
      ['LOGINV(Z5,0,1)', '#N/A'],
      ['CONFIDENCE(Z4,2,4)', '#VALUE!'],
      ['CONFIDENCE(0.05,2,Z5)', '#N/A'],
    ]);
  });

  test('an inverse and its distribution cancel', () => {
    // One unit in the last place of 0.3 is 5.6×10^-17, and of 0.975 is 1.1×10^-16.
    within('NORMDIST(NORMINV(0.3,3,2),3,2,TRUE)-0.3', 0, 2.3e-16);
    within('LOGNORMDIST(LOGINV(0.3,1,2),1,2)-0.3', 0, 2.3e-16);
    within('NORMSDIST(NORMSINV(0.975))-0.975', 0, 2.3e-16);
    within('NORMSDIST(1)+NORMSDIST(-1)', 1, 2.3e-16);
    // 1 - 0.975 is not 0.05/2 as a double: the two calls differ by that rounding.
    within('CONFIDENCE(0.05,2,4)-NORMSINV(0.975)', 0, 4e-15);
    // 1/√(2π), the density at the mean of 18.17.7.229.
    near('NORMDIST(0,0,1,FALSE)', 0.3989422804014327, 2 ** -52);
  });
});

describe('the stated domain errors of ECMA-376', () => {
  test('a standard deviation of 0 or less is #NUM!', () => {
    cases([
      ['NORMDIST(3,3,0,TRUE)', '#NUM!'],
      ['NORMDIST(3,3,Z1,TRUE)', '#NUM!'],
      ['NORMDIST(3,3,-1,FALSE)', '#NUM!'],
      ['NORMINV(0.5,3,0)', '#NUM!'],
      ['NORMINV(0.5,3,Z1)', '#NUM!'],
      ['LOGNORMDIST(1,0,0)', '#NUM!'],
      ['LOGNORMDIST(1,0,Z1)', '#NUM!'],
      ['LOGINV(0.5,0,0)', '#NUM!'],
      ['CONFIDENCE(0.05,0,1)', '#NUM!'],
      ['CONFIDENCE(0.05,Z1,4)', '#NUM!'],
    ]);
  });

  test('a probability of 0 or less, or of 1 or more, is #NUM!', () => {
    cases([
      ['NORMSINV(0)', '#NUM!'],
      ['NORMSINV(1)', '#NUM!'],
      ['NORMSINV(Z1)', '#NUM!'],
      ['NORMSINV(Z2)', '#NUM!'],
      ['NORMSINV(Z3)', '#NUM!'],
      ['NORMSINV(Y1:Y3)', '#NUM!'],
      ['NORMSINV(-0.5)', '#NUM!'],
      ['NORMINV(0,3,2)', '#NUM!'],
      ['NORMINV(Z2,3,2)', '#NUM!'],
      ['LOGINV(0,0,1)', '#NUM!'],
      ['LOGINV(Z3,0,1)', '#NUM!'],
    ]);
  });

  test('LOGNORMDIST of an x of 0 or less, and CONFIDENCE outside its domain, are #NUM!', () => {
    cases([
      ['LOGNORMDIST(0,0,1)', '#NUM!'],
      ['LOGNORMDIST(Z1,0,1)', '#NUM!'],
      ['LOGNORMDIST(-1,0,1)', '#NUM!'],
      ['CONFIDENCE(0,1,1)', '#NUM!'],
      ['CONFIDENCE(1,1,1)', '#NUM!'],
      ['CONFIDENCE(Z1,2,4)', '#NUM!'],
      ['CONFIDENCE(Z2,2,4)', '#NUM!'],
      ['CONFIDENCE(0.05,2,Z1)', '#NUM!'],
      // size is truncated to an integer before the bound (18.17.7.47).
      ['CONFIDENCE(0.05,1,0.5)', '#NUM!'],
    ]);
    near('CONFIDENCE(0.05,2,4.9)', 1.9599639845400543, EXACT);
  });
});

describe('CONFIDENCE for each alpha between 0 and 1 (18.17.7.47)', () => {
  test('a small alpha keeps its digits, below the spacing of doubles at 1 too', () => {
    near('CONFIDENCE(1E-10,1,1)', 6.466951087240516, 1e-14);
    near('CONFIDENCE(1E-14,1,1)', 7.739256319504373, 1e-14);
    near('CONFIDENCE(1.2E-16,1,1)', 8.283109489000914, 1e-14);
    near('CONFIDENCE(2.3E-16,1,1)', 8.205308251442416, 1e-14);
    near('CONFIDENCE(1E-17,1,1)', 8.573944076720883, 1e-14);
    near('CONFIDENCE(1E-300,1,1)', 37.06578788077213, 1e-14);
    // The half of the least double is 0. Its tail is at 38.4854….
    within('CONFIDENCE(4.94065645841247E-324,1,1)', 38.4854, 1e-4);
    near('NORMSINV(1E-17)', -8.493793224109599, 1e-14);
  });

  test('an alpha near 1 keeps the digits of 1 - alpha', () => {
    // 1 - alpha is 2^-20 exactly, and the value is √(π/2) (1 - alpha) to first order.
    near('CONFIDENCE(0.99999904632568359375,1,1)', Math.sqrt(Math.PI / 2) * 2 ** -20, 1e-12);
    expect(value('NORMSINV(0.5)')).toBe('0');
  });

  test('a size that is not a definite integer is not calculated', () => {
    expect(value('CONFIDENCE(0.05,1,0.57*100)')).toBe('function-not-calculated CONFIDENCE');
    expect(value('CONFIDENCE(2,1,0.57*100)')).toBe('#NUM!');
  });
});

describe('boundaries and refusals', () => {
  test('a text cumulative-flag has no logical value (design D3)', () => {
    cases([
      ['NORMDIST(3,3,2,Z3)', 'text-conversion'],
      ['NORMDIST(3,3,2,Z4)', 'text-conversion'],
      ['NORMDIST(3,3,2,"TRUE")', 'text-conversion'],
      ['NORMDIST(3,3,2,1)', '0.5'],
      ['NORMDIST(3,3,2,0)', String(0.3989422804014327 / 2)],
    ]);
  });

  test('a result that is not finite is #NUM! (18.17.5.4)', () => {
    cases([
      ['NORMDIST(0,0,1E-310,FALSE)', '#NUM!'],
      ['NORMINV(0.9,1E+308,1E+308)', '#NUM!'],
      ['LOGINV(0.5,710,1)', '#NUM!'],
      ['LOGINV(0.5,-746,1)', '0'],
      ['NORMDIST(1E+308,-1E+308,1,TRUE)', '1'],
      ['NORMDIST(-1E+308,1E+308,1,FALSE)', '0'],
      ['NORMSDIST(-40)', '0'],
      ['NORMSDIST(40)', '1'],
    ]);
    within('NORMSINV(1E-300)', -37.0470962993612, 1e-12);
    // ln(10^-300) is about -690.8, and the tail there is below the least double.
    expect(value('LOGNORMDIST(1E-300,0,1)')).toBe('0');
    // The lower tail at -20 is 2.7536241186062337×10^-89 (`distribution.test.ts`).
    near('NORMDIST(-37,3,2,TRUE)', 2.7536241186062337e-89, 1e-14);
  });

  test('the leftmost stop comes first, an unsupported one before an error', () => {
    cases([
      ['NORMDIST(1/0,Z5,1,TRUE)', '#DIV/0!'],
      ['NORMDIST(Z5,1/0,1,TRUE)', '#N/A'],
      ['NORMSINV(SQRT(2))', 'function-not-calculated SQRT'],
      ['NORMDIST(1/0,1,1,SQRT(2))', 'function-not-calculated SQRT'],
      ['NORMINV(0,0,Z4)', '#VALUE!'],
      ['CONFIDENCE(2,Z4,1)', '#VALUE!'],
    ]);
  });

  test('a step budget stops an inverse and a tail, with no partial value', () => {
    expect(value('NORMSINV(0.001)', { limits: { maxRunSteps: 50 } })).toBe('limit');
    expect(value('NORMSDIST(2)', { limits: { maxRunSteps: 50 } })).toBe('limit');
    expect(value('NORMSDIST(2)', { limits: { maxRunSteps: 200 } })).not.toBe('limit');
    expect(value('CONFIDENCE(0.002,1,1)', { limits: { maxRunSteps: 100 } })).toBe('limit');
  });
});
