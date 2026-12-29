/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The reciprocal trigonometric and hyperbolic calls of the additional math family. No record
// covers them, so each expected value is the closed form of the mathematical function, worked
// out apart from the engine, and compares its first 14 or 15 significant digits.
import { describe, expect, test } from 'bun:test';
import { check, refused, run, value } from './eval';

describe('additional math family: reciprocal trigonometric calls', () => {
  test('COT, CSC and SEC: closed forms, signs and periodic values', () => {
    check([
      ['COT(1)', 0.642092615934331, 15],
      ['COT(2)', -0.457657554360286, 15],
      ['COT(-0.5)', -1.83048772171245, 15],
      ['CSC(1)', 1.18839510577812, 15],
      ['CSC(2)', 1.09975017029462, 15],
      ['CSC(3)', 7.0861673957372, 14],
      ['SEC(1)', 1.85081571768093, 15],
      ['SEC(2)', -2.40299796172238, 15],
      ['SEC(0)', 1],
      ['SEC(-1)', 1.85081571768093, 15],
    ]);
  });

  test('COT, CSC: the pole at 0, also as -0, is refused; a value past the double range is #NUM!', () => {
    check([
      ['COT(0)', refused('COT')],
      ['COT(-0)', refused('COT')],
      ['CSC(0)', refused('CSC')],
      ['CSC(-0)', refused('CSC')],
      // An empty cell is 0 (design D3): the pole again.
      ['COT(Z1)', refused('COT')],
      ['COT(1E-310)', '#NUM!'],
      ['CSC(1E-310)', '#NUM!'],
      ['CSC(-1E-310)', '#NUM!'],
      // A subnormal x far from the pole keeps a finite value.
      ['CSC(1E-300)', 1e300, 15],
    ]);
  });

  test('COTH, CSCH and SECH: closed forms, symmetry and saturation', () => {
    check([
      ['COTH(1)', 1.31303528549933, 15],
      ['COTH(-1)', -1.31303528549933, 15],
      ['COTH(0.25)', 4.0829881650736, 14],
      ['COTH(800)', 1],
      ['COTH(-800)', -1],
      ['CSCH(1)', 0.850918128239322, 15],
      ['CSCH(-2)', -0.275720564771783, 15],
      ['CSCH(800)', 0],
      ['SECH(1)', 0.648054273663885, 15],
      ['SECH(-1)', 0.648054273663885, 15],
      ['SECH(3)', 0.0993279274194332, 15],
      ['SECH(0)', 1],
      ['SECH(800)', 0],
      ['SECH(-800)', 0],
    ]);
  });

  test('COTH, CSCH: the pole at 0 is refused; a value past the double range is #NUM!', () => {
    check([
      ['COTH(0)', refused('COTH')],
      ['COTH(-0)', refused('COTH')],
      ['CSCH(0)', refused('CSCH')],
      ['CSCH(Z1)', refused('CSCH')],
      ['COTH(1E-310)', '#NUM!'],
      ['CSCH(1E-310)', '#NUM!'],
    ]);
  });

  test('ACOT: the principal value for x > 0; x <= 0 is refused', () => {
    check([
      ['ACOT(1)', 0.785398163397448, 15],
      ['ACOT(2)', 0.463647609000806, 15],
      ['ACOT(1E+10)', 1e-10, 15],
      ['ACOT(1E+300)', 1e-300, 15],
      ['ACOT(1E-300)', 1.5707963267949, 14],
      ['ACOT(0)', refused('ACOT')],
      ['ACOT(-0)', refused('ACOT')],
      ['ACOT(-1)', refused('ACOT')],
      ['ACOT(-1E-300)', refused('ACOT')],
      ['ACOT(Z1)', refused('ACOT')],
    ]);
  });

  test('ACOTH: atanh(1/x) for |x| > 1; |x| <= 1 is refused', () => {
    check([
      ['ACOTH(2)', 0.549306144334055, 15],
      ['ACOTH(-3)', -0.346573590279973, 15],
      ['ACOTH(1.0000001)', 8.40562144, 10],
      ['ACOTH(1E+300)', 1e-300, 15],
      ['ACOTH(1)', refused('ACOTH')],
      ['ACOTH(-1)', refused('ACOTH')],
      ['ACOTH(0.5)', refused('ACOTH')],
      ['ACOTH(0)', refused('ACOTH')],
      ['ACOTH(Z2)', refused('ACOTH')],
    ]);
  });

  test('coercion of the argument by design D3, implicit intersection and error order', () => {
    check([
      // Z3 is the text "2", Z2 is TRUE, Y1:Y3 meets Y2 (2) at row 2.
      ['COT(Z3)', -0.457657554360286, 15],
      ['COT(Z2)', 0.642092615934331, 15],
      ['COT(Y1:Y3)', -0.457657554360286, 15],
      ['SEC(Z1)', 1],
      ['COT(Z4)', '#VALUE!'],
      ['SECH(Z5)', '#N/A'],
      ['COT("1")', 0.642092615934331, 15],
      ['COT(TRUE)', 0.642092615934331, 15],
      ['ACOT(1/0)', '#DIV/0!'],
      // A refused inner call stops the outer call: the reason is the inner one.
      ['SEC(COT(0))', refused('COT')],
    ]);
  });

  test('argument counts outside 1 are refused', () => {
    for (const name of ['COT', 'CSC', 'SEC', 'COTH', 'CSCH', 'SECH', 'ACOT', 'ACOTH']) {
      expect(value(`${name}()`)).toBe(refused(name));
      expect(value(`${name}(1,2)`)).toBe(refused(name));
    }
  });

  test('each call does a fixed amount of work', () => {
    // Two nodes: the call and its literal.
    expect(run('SECH(1E+300)').steps).toBe(2);
    expect(run('COT(Y1:Y3)').steps).toBe(run('COT(Y2)').steps);
  });
});
