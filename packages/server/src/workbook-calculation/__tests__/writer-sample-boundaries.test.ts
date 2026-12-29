/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { expect, test } from 'bun:test';
import { check, refuse } from './numerical-inputs';
import { c, expected, f, manual, row, session } from './writer-functions';

// ECMA-376 Part 1, 18.17.7.19.
test('The AVERAGEA function retains a small addend between opposite magnitudes', () => {
  check('AVERAGEA(1E308,3,-1E308)', 1);
});

// ECMA-376 Part 1, 18.17.7.356.
test('The ZTEST function retains a sample deviation below the square range', () => {
  check('ZTEST({-1E-250,1E-250},0)', 0.5, 1e-14);
});

test('The Z.TEST function centers two values whose mean falls between representable numbers', () => {
  check(
    '_xlfn.Z.TEST({9007199254740992,9007199254740994},9007199254740992)',
    0.15865525393145707,
    1e-14
  );
});

// ECMA-376 Part 1, 18.17.7.356.
test('The ZTEST function uses a supplied deviation with an overflowing sum', () => {
  check('ZTEST({1E308,1E308},1E308,1)', 0.5, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.128.
test('The FTEST function preserves the variance ratio of very small data', () => {
  check('FTEST({1E-210,2E-210,3E-210},{1E-210,2E-210,4E-210})', 0.6, 1e-14);
});

test('The F.TEST function preserves the variance ratio of very large data', () => {
  check('_xlfn.F.TEST({1E210,2E210,3E210},{1E210,2E210,4E210})', 0.6, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function pairs inputs whose differences exceed the number range', () => {
  check('TTEST({1E308,-1E308},{-1E308,1E308},2,1)', 1);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function pools variances when each square underflows', () => {
  check('TTEST({1E-220,2E-220,3E-220},{1E-220,2E-220,4E-220},2,2)', 0.767643915238904, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function allows different sample sizes with unequal variances', () => {
  check('TTEST({1,2,3},{4,8,9,12},2,3)', 0.026653473055845422, 1e-14);
});

test('The T.TEST function updates the unequal variance test when a sample changes', () => {
  check('_xlfn.T.TEST(Inputs!A1:A5,Inputs!J1:J5,2,3)', 0.19208035506576365, 1e-13, {
    ref: 'A5',
    value: 8,
    after: 0.34983731339187063,
  });
});

test('The T.TEST function reports zero error for two constant samples', () => {
  check('_xlfn.T.TEST({1,1},{2,2},2,3)', '#DIV/0!');
});

// ECMA-376 Part 1, 18.17.7.38.
test('The CHITEST function returns a vanishing upper tail for a large discrepancy', () => {
  check('CHITEST({1E308,2},{1,2})', 0);
});

// ECMA-376 Part 1, 18.17.7.37.
test('The CHIINV function finds a finite root for a small upper tail', () => {
  check('CHIINV(1E-240,5)', 1123.6704419773328, 2e-10);
});

// ECMA-376 Part 1, 18.17.7.131.
test('The GAMMADIST function retains the low probability at shape ten', () => {
  check('GAMMADIST(1E-20,10,1,TRUE)', 1e-200 / 3628800, 1e-218);
});

// ECMA-376 Part 1, 18.17.7.132.
test('The GAMMAINV function inverts a small exponential probability', () => {
  check('GAMMAINV(1E-175,1,1)', 1e-175, 1e-187);
});

// ECMA-376 Part 1, 18.17.7.28.
test('The BETAINV function keeps resolution close to one under reflection', () => {
  check('BETAINV(1E-240,1000,1)', 10 ** -0.24, 1e-13);
});

test('The BETA.INV function resolves a small quantile near zero', () => {
  check('_xlfn.BETA.INV(1E-175,2,1)', Math.sqrt(1e-175), 1e-99);
});

test('The F.INV.RT function uses both beta coordinates in an extreme ratio', () => {
  check('_xlfn.F.INV.RT(1E-175,2,2)', 1e175, 1e163);
});

// ECMA-376 Part 1, 18.17.7.325.
test('The TINV function keeps a finite one degree quantile past the square range', () => {
  check('TINV(1E-240,1)', (2 / Math.PI) * 1e240, 1e228);
});

// ECMA-376 Part 1, 18.17.7.47: each alpha between 0 and 1 has a value.
test('The CONFIDENCE function keeps an alpha below the spacing of numbers at one', () => {
  check('CONFIDENCE(Inputs!M1,1,1)', 1.5341205443525463, 1e-14, {
    ref: 'M1',
    value: 1e-17,
    after: 8.573944076720883,
  });
});

test('The CONFIDENCE.NORM function keeps an alpha below the spacing of numbers at one', () => {
  check('_xlfn.CONFIDENCE.NORM(Inputs!M1,1,1)', 1.5341205443525463, 1e-14, {
    ref: 'M1',
    value: 1e-300,
    after: 37.06578788077213,
  });
});

test('The CONFIDENCE.T function keeps the digits of a small alpha', () => {
  check('_xlfn.CONFIDENCE.T(1E-10,1,1001)', 0.20660914603382835, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.64: the smallest count whose cumulative value reaches alpha.
test('The CRITBINOM function takes the count whose cumulative value equals alpha', () => {
  // The cumulative values of one trial are 1 - p and 1.
  check('CRITBINOM(1,0.875,Inputs!M1)', 0, 0, { ref: 'M1', value: 0.13, after: 1 });
  check('CRITBINOM(1,0.9,0.1)', 0);
  check('CRITBINOM(2,0.7,BINOMDIST(0,2,0.7,TRUE))', 0);
});

test('The BINOM.INV function takes the count whose cumulative value equals alpha', () => {
  check('_xlfn.BINOM.INV(2,0.1,0.81)', 0);
});

test('The CRITBINOM function finds a count far below the mean', () => {
  check('CRITBINOM(1000,0.5,1E-30)', 321);
});

// ECMA-376 Part 1, 18.17.5.4: the value closest to a result below the least number is 0.
test('The F.INV function gives zero for a quantile below the least number', () => {
  check('_xlfn.F.INV(1E-200,1,5)', 0);
});

test('The T.INV.2T function gives zero for the whole probability', () => {
  check('_xlfn.T.INV.2T(1,3)', 0);
});

test('The CHISQ.INV function gives zero for no probability', () => {
  check('_xlfn.CHISQ.INV(0,3)', 0);
});

test('The CHISQ.INV.RT function gives zero for the whole probability', () => {
  check('_xlfn.CHISQ.INV.RT(1,3)', 0);
});

// ECMA-376 Part 1, 18.17.7.133: ln Γ(2 + u) is (1 - γ)u + (π²/6 - 1)u²/2 for a small u.
test('The GAMMALN function keeps its digits next to a zero', () => {
  const u = 2 ** -20;
  const wanted = (1 - 0.5772156649015329) * u + ((Math.PI ** 2 / 6 - 1) / 2) * u * u;
  check(`GAMMALN(${2 + u})`, wanted, 1e-18);
});

test('A calculated position or count on a boundary keeps its stored value', () => {
  // 0.07*100 is 7.000000000000001 and 0.57*100 is 56.99999999999999.
  refuse('LARGE({9,8,7,6,5,4,3,2,1},0.07*100)', 'LARGE');
  refuse('QUARTILE(Inputs!A1:A5,(1-0.9)*10)', 'QUARTILE');
  refuse('BINOMDIST(0.57*100,100,0.5,TRUE)', 'BINOMDIST');
  refuse('TDIST(2,0.57*100,1)', 'TDIST');
  refuse('_xlfn.PERMUTATIONA(4.35*100,1)', 'PERMUTATIONA');
});

test('An edit to a small alpha or to an open position stops no other formula', () => {
  const book = session(
    manual([
      { name: 'Inputs', rows: row(1, [c('A1', 0.125), c('B1', 0.03)]) },
      {
        name: 'Result',
        rows: row(1, [
          f('A1', 'CONFIDENCE(Inputs!A1,1,1)'),
          f('B1', 'LARGE({9,8,7,6,5,4,3,2,1},Inputs!B1*100)'),
          f('C1', 'Inputs!B1+1'),
        ]),
      },
    ])
  );
  try {
    book.run();
    const before = [book.read('A1'), book.read('B1'), book.read('C1')];
    expect(before[1]).toEqual(expected(7));
    book.edit('A1', { type: 'number', value: 1e-17 });
    book.edit('B1', { type: 'number', value: 0.07 });
    for (const ref of ['A1', 'B1', 'C1'])
      expect(() => book.read(ref)).toThrow(/^Result![ABC]1 is /);
    expect(book.run().result.complete).toBe(false);
    const alpha = book.read('A1');
    expect(alpha.kind === 'number' && Math.abs(alpha.value - 8.573944076720883)).toBeLessThan(
      1e-14
    );
    expect(book.read('B1')).toMatchObject({ kind: 'unsupported', subject: 'LARGE' });
    expect(book.read('C1')).toEqual(expected(1.07));
    book.undo();
    book.undo();
    expect(book.run().result.complete).toBe(true);
    expect([book.read('A1'), book.read('B1'), book.read('C1')]).toEqual(before);
    const copy = session(book.save().bytes);
    try {
      copy.run({ kind: 'rebuild' });
      expect([copy.read('A1'), copy.read('B1'), copy.read('C1')]).toEqual(before);
    } finally {
      copy.dispose();
    }
  } finally {
    book.dispose();
  }
});
