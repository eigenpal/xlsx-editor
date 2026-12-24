/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.
test('BETA.DIST integrates a linear density on a shifted interval', () => {
  check('_xlfn.BETA.DIST(Inputs!A3,2,1,TRUE,2,6)', 1 / 16, 1e-14, {
    ref: 'A3',
    value: 4,
    after: 0.25,
  });
});
test('BETA.DIST uses zero and one as its bounds', () => {
  check('_xlfn.BETA.DIST(0.375,2,1,TRUE)', 9 / 64, 1e-14);
});
test('BETA.DIST keeps a nonunit upper bound after an empty lower slot', () => {
  check('_xlfn.BETA.DIST(1,2,1,TRUE,,4)', 1 / 16, 1e-14);
});
test('BETA.DIST keeps a supplied lower bound with default upper bound', () => {
  check('_xlfn.BETA.DIST(0.75,2,1,TRUE,0.5)', 0.25, 1e-14);
});
test('BETA.DIST divides the density by the interval width', () => {
  check('_xlfn.BETA.DIST(Inputs!A3,2,1,FALSE,2,6)', 1 / 8, 1e-14);
});
test('BETA.DIST interprets numeric false as the density selector', () => {
  check('_xlfn.BETA.DIST(3,2,1,0,2,6)', 1 / 8, 1e-14);
});
test('BETA.DIST refuses the disputed empty upper bound', () => {
  refuse('_xlfn.BETA.DIST(0.5,2,1,TRUE,0,)', 'BETA.DIST');
});
test('BETA.INV solves a quadratic cumulative probability on shifted bounds', () => {
  check('_xlfn.BETA.INV(Inputs!M2,2,1,2,6)', 4, 1e-13, { ref: 'M2', value: 0.0625, after: 3 });
});
test('BETA.INV uses the unit interval without supplied bounds', () => {
  check('_xlfn.BETA.INV(0.0625,2,1)', 0.25, 1e-14);
});
test('BETA.INV uses zero before an explicit upper endpoint', () => {
  check('_xlfn.BETA.INV(0.0625,2,1,,4)', 1, 1e-13);
});
test('BETA.INV keeps the lower endpoint at a half', () => {
  check('_xlfn.BETA.INV(0.25,2,1,0.5)', 0.75, 1e-14);
});
test('BETA.INV selects the lower bound from a cell', () => {
  check('_xlfn.BETA.INV(0.25,1,1,Inputs!A1,9)', 3, 1e-13);
});
test('BETA.INV refuses an empty upper endpoint', () => {
  refuse('_xlfn.BETA.INV(0.5,2,1,0,)', 'BETA.INV');
});
test('BETA.INV converts the first shape from text', () => {
  check('_xlfn.BETA.INV(0.5625,"2",1)', 0.75, 1e-14);
});
test('CHISQ.DIST returns the density for four degrees of freedom', () => {
  check('_xlfn.CHISQ.DIST(Inputs!A2,4,FALSE)', 0.5 / Math.E, 1e-14, {
    ref: 'A2',
    value: 4,
    after: Math.exp(-2),
  });
});
test('CHISQ.DIST integrates the four degree density', () => {
  check('_xlfn.CHISQ.DIST(Inputs!A4,4,TRUE)', 1 - 3 * Math.exp(-2), 1e-14);
});
test('CHISQ.DIST truncates the supplied degrees of freedom', () => {
  check('_xlfn.CHISQ.DIST(4,4.7,1)', 1 - 3 * Math.exp(-2), 1e-14);
});
test('CHISQ.DIST.RT sums the right tail for four degrees', () => {
  check('_xlfn.CHISQ.DIST.RT(Inputs!A4,4)', 3 * Math.exp(-2), 1e-14, {
    ref: 'A4',
    value: 2,
    after: 2 / Math.E,
  });
});
test('CHISQ.DIST.RT truncates fractional degrees of freedom', () => {
  check('_xlfn.CHISQ.DIST.RT(4,4.9)', 3 * Math.exp(-2), 1e-14);
});
test('CHISQ.DIST.RT uses the supplied degrees from a cell', () => {
  check('_xlfn.CHISQ.DIST.RT(2,Inputs!A4)', 2 / Math.E, 1e-14);
});
test('CHISQ.INV solves the lower exponential tail', () => {
  check('_xlfn.CHISQ.INV(Inputs!M1,2)', -2 * Math.log(7 / 8), 1e-13, {
    ref: 'M1',
    value: 0.5,
    after: 2 * Math.LN2,
  });
});
test('CHISQ.INV truncates the degree before the inverse', () => {
  check('_xlfn.CHISQ.INV(0.125,2.9)', -2 * Math.log(7 / 8), 1e-13);
});
test('CHISQ.INV solves a higher quantile from a cell', () => {
  check('_xlfn.CHISQ.INV(1-Inputs!M1,2)', 6 * Math.LN2, 1e-13);
});
test('CHISQ.INV.RT solves the upper exponential tail', () => {
  check('_xlfn.CHISQ.INV.RT(Inputs!M1,2)', 6 * Math.LN2, 1e-13, {
    ref: 'M1',
    value: 0.5,
    after: 2 * Math.LN2,
  });
});
test('CHISQ.INV.RT truncates the degrees before searching', () => {
  check('_xlfn.CHISQ.INV.RT(0.125,2.8)', 6 * Math.LN2, 1e-13);
});
test('CHISQ.INV.RT solves a low quantile from a cell', () => {
  check('_xlfn.CHISQ.INV.RT(1-Inputs!M1,2)', -2 * Math.log(7 / 8), 1e-13);
});
test('CHISQ.TEST compares a three item sample with expected counts', () => {
  check('_xlfn.CHISQ.TEST({2;1;0},{1;1;1})', 1 / Math.E, 1e-14);
});
test('CHISQ.TEST uses two degrees of freedom for a row of counts', () => {
  check('_xlfn.CHISQ.TEST({4,2,0},{2,2,2})', Math.exp(-2), 1e-14);
});
test('CHISQ.TEST matches the observed counts exactly', () => {
  check('_xlfn.CHISQ.TEST(Inputs!J1:J3,Inputs!J1:J3)', 1, 1e-14);
});
test('CHISQ.TEST refuses a logical entry in observed frequencies', () => {
  refuse('_xlfn.CHISQ.TEST({2,TRUE,0},{1,1,1})', 'CHISQ.TEST');
});
test('EXPON.DIST saves a density at a positive time', () => {
  check('_xlfn.EXPON.DIST(Inputs!A2,0.5,FALSE)', 0.5 / Math.E, 1e-14, {
    ref: 'A2',
    value: 4,
    after: 0.5 * Math.exp(-2),
  });
});
test('EXPON.DIST integrates the density from zero', () => {
  check('_xlfn.EXPON.DIST(Inputs!A2,0.5,TRUE)', 1 - 1 / Math.E, 1e-14);
});
test('EXPON.DIST uses a nonzero cumulative flag', () => {
  check('_xlfn.EXPON.DIST(2,0.5,2)', 1 - 1 / Math.E, 1e-14);
});
test('F.DIST saves the density of a variance ratio', () => {
  check('_xlfn.F.DIST(Inputs!A4,2,2,FALSE)', 1 / 25, 1e-14, { ref: 'A4', value: 2, after: 1 / 9 });
});
test('F.DIST integrates a rational density', () => {
  check('_xlfn.F.DIST(Inputs!A4,2,2,TRUE)', 4 / 5, 1e-14);
});
test('F.DIST truncates both degrees of freedom', () => {
  check('_xlfn.F.DIST(4,2.1,2.9,1)', 4 / 5, 1e-14);
});
test('F.DIST.RT saves the complementary probability of a ratio', () => {
  check('_xlfn.F.DIST.RT(Inputs!A4,2,2)', 1 / 5, 1e-14, { ref: 'A4', value: 2, after: 1 / 3 });
});
test('F.DIST.RT truncates the numerator and denominator degrees', () => {
  check('_xlfn.F.DIST.RT(4,2.1,2.9)', 1 / 5, 1e-14);
});
test('F.DIST.RT evaluates the opposite tail of a reciprocal ratio', () => {
  check('_xlfn.F.DIST.RT(Inputs!M2,2,2)', 4 / 5, 1e-14);
});
test('F.INV solves a rational lower tail', () => {
  check('_xlfn.F.INV(Inputs!M1,2,2)', 1 / 7, 1e-13, { ref: 'M1', value: 0.5, after: 1 });
});
test('F.INV solves a quantile above the median', () => {
  check('_xlfn.F.INV(1-Inputs!M1,2,2)', 7, 1e-13);
});
test('F.INV truncates the two degrees before searching', () => {
  check('_xlfn.F.INV(0.125,2.1,2.9)', 1 / 7, 1e-13);
});
test('F.INV.RT solves a rational upper tail', () => {
  check('_xlfn.F.INV.RT(Inputs!M1,2,2)', 7, 1e-13, { ref: 'M1', value: 0.5, after: 1 });
});
test('F.INV.RT solves a quantile below the median', () => {
  check('_xlfn.F.INV.RT(1-Inputs!M1,2,2)', 1 / 7, 1e-13);
});
test('F.INV.RT truncates degrees before the upper search', () => {
  check('_xlfn.F.INV.RT(0.125,2.1,2.9)', 7, 1e-13);
});
test('F.TEST uses both tails for a variance ratio of four', () => {
  check('_xlfn.F.TEST(Inputs!B1:B3,Inputs!A1:A3)', 2 / 5, 1e-14, {
    ref: 'B3',
    value: 5,
    after: 6 / 7,
  });
});
test('F.TEST preserves probability when swapping two series', () => {
  check('_xlfn.F.TEST({-1;0;1},{-2;0;2})', 2 / 5, 1e-14);
});
test('F.TEST returns the first supplied error', () => {
  check('_xlfn.F.TEST(#N/A,#VALUE!)', '#N/A');
});
test('F.TEST excludes logical and text entries from the two samples', () => {
  check('_xlfn.F.TEST({-1;0;TRUE;1},{-2;0;"4";2})', 2 / 5, 1e-14);
});
test('GAMMA uses a positive half integer argument', () => {
  check('_xlfn.GAMMA(Inputs!M3)', Math.sqrt(Math.PI), 1e-14, {
    ref: 'M3',
    value: 1.5,
    after: Math.sqrt(Math.PI) / 2,
  });
});
test('GAMMA uses the recurrence below zero', () => {
  check('_xlfn.GAMMA(-Inputs!M3)', -2 * Math.sqrt(Math.PI), 1e-13);
});
test('GAMMA converts an integer in text', () => {
  check('_xlfn.GAMMA("7")', 720, 1e-11);
});
test('GAMMA propagates an argument error', () => {
  check('_xlfn.GAMMA(Inputs!I4)', '#N/A');
});
test('GAMMA.DIST saves the shape two density at its scale', () => {
  check('_xlfn.GAMMA.DIST(Inputs!A3,2,3,FALSE)', 1 / (3 * Math.E), 1e-14, {
    ref: 'A3',
    value: 6,
    after: (2 * Math.exp(-2)) / 3,
  });
});
test('GAMMA.DIST integrates the shape two density', () => {
  check('_xlfn.GAMMA.DIST(Inputs!A3,2,3,TRUE)', 1 - 2 / Math.E, 1e-14);
});
test('GAMMA.DIST uses a numeric cumulative flag', () => {
  check('_xlfn.GAMMA.DIST(3,2,3,1)', 1 - 2 / Math.E, 1e-14);
});
test('GAMMA.INV recovers an exponential duration at scale three', () => {
  check('_xlfn.GAMMA.INV(Inputs!M1,1,3)', -3 * Math.log(7 / 8), 1e-13, {
    ref: 'M1',
    value: 0.5,
    after: 3 * Math.LN2,
  });
});
test('GAMMA.INV uses a high quantile in the exponential case', () => {
  check('_xlfn.GAMMA.INV(1-Inputs!M1,1,3)', 9 * Math.LN2, 1e-13);
});
test('GAMMA.INV reads the scale from text', () => {
  check('_xlfn.GAMMA.INV(0.75,1,"3")', 6 * Math.LN2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.133.
test('GAMMALN saves the logarithm of a half integer gamma value', () => {
  check('GAMMALN(Inputs!M3)', Math.log(Math.PI) / 2, 1e-14, {
    ref: 'M3',
    value: 1.5,
    after: Math.log(Math.PI) / 2 - Math.LN2,
  });
});
test('GAMMALN returns zero at the second integer', () => {
  check('GAMMALN(2)', 0, 1e-14);
});
test('GAMMALN uses the fourth factorial from five', () => {
  check('GAMMALN(Inputs!A5)', Math.log(24), 1e-14);
});
test('GAMMALN accepts integer text before computing the logarithm', () => {
  check('GAMMALN("4")', Math.log(6), 1e-14);
});
test('GAMMALN.PRECISE saves the log gamma at a half', () => {
  check('_xlfn.GAMMALN.PRECISE(Inputs!M3)', Math.log(Math.PI) / 2, 1e-14, {
    ref: 'M3',
    value: 1.5,
    after: Math.log(Math.PI) / 2 - Math.LN2,
  });
});
test('GAMMALN.PRECISE uses the sixth factorial from seven', () => {
  check('_xlfn.GAMMALN.PRECISE(Inputs!J4)', Math.log(720), 1e-14);
});
test('GAMMALN.PRECISE accepts an integer text argument', () => {
  check('_xlfn.GAMMALN.PRECISE("6")', Math.log(120), 1e-14);
});
test('WEIBULL.DIST saves the shape three density at its scale', () => {
  check('_xlfn.WEIBULL.DIST(Inputs!A3,3,3,FALSE)', 1 / Math.E, 1e-14, {
    ref: 'A3',
    value: 6,
    after: 4 * Math.exp(-8),
  });
});
test('WEIBULL.DIST uses the cumulative probability at the scale', () => {
  check('_xlfn.WEIBULL.DIST(Inputs!A3,3,3,TRUE)', 1 - 1 / Math.E, 1e-14);
});
test('WEIBULL.DIST uses numeric false to request density', () => {
  check('_xlfn.WEIBULL.DIST(3,3,3,0)', 1 / Math.E, 1e-14);
});
