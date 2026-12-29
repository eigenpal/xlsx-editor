/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.
test('CONFIDENCE.NORM uses a two deviation interval with nine observations', () => {
  check('_xlfn.CONFIDENCE.NORM(0.04550026389635842,Inputs!A3,9)', 2, 1e-13, {
    ref: 'A3',
    value: 6,
    after: 4,
  });
});
test('CONFIDENCE.NORM truncates the supplied sample size', () => {
  check('_xlfn.CONFIDENCE.NORM(0.04550026389635842,3,9.9)', 2, 1e-13);
});
test('CONFIDENCE.NORM propagates the first input error', () => {
  check('_xlfn.CONFIDENCE.NORM(#N/A,#VALUE!,9)', '#N/A');
});
test('CONFIDENCE.NORM uses the supplied sample size from a cell', () => {
  check('_xlfn.CONFIDENCE.NORM(0.04550026389635842,Inputs!A3,Inputs!A4)', 3, 1e-13, {
    ref: 'A4',
    value: 9,
    after: 2,
  });
});
test('CONFIDENCE.T uses a Cauchy interval for two observations', () => {
  check('_xlfn.CONFIDENCE.T(0.25,Inputs!A2,2)', 2 + Math.SQRT2, 1e-13, {
    ref: 'A2',
    value: 4,
    after: 4 + 2 * Math.SQRT2,
  });
});
test('CONFIDENCE.T truncates the sample size before selecting degrees', () => {
  check('_xlfn.CONFIDENCE.T(0.25,2,2.9)', 2 + Math.SQRT2, 1e-13);
});
test('CONFIDENCE.T keeps the first cell error', () => {
  check('_xlfn.CONFIDENCE.T(#VALUE!,#N/A,2)', '#VALUE!');
});
test('CONFIDENCE.T reads the significance and size from cells', () => {
  check('_xlfn.CONFIDENCE.T(Inputs!M2,2,Inputs!A2)', 2 + Math.SQRT2, 1e-13, {
    ref: 'M2',
    value: 0.5,
    after: Math.SQRT2,
  });
});
test('GAUSS saves the signed mass between zero and a negative coordinate', () => {
  check('_xlfn.GAUSS(-Inputs!A2)', -0.4772498680518208, 1e-15, {
    ref: 'A2',
    value: -2,
    after: 0.4772498680518208,
  });
});
test('GAUSS accepts the integer coordinate as text', () => {
  check('_xlfn.GAUSS("2")', 0.4772498680518208, 1e-15);
});
test('GAUSS keeps the coordinate error', () => {
  check('_xlfn.GAUSS(Inputs!I4)', '#N/A');
});
test('GAUSS uses the upper half of the symmetric distribution', () => {
  check('_xlfn.GAUSS(Inputs!A2)', 0.4772498680518208, 1e-15);
});
test('LOGNORM.DIST computes a lower lognormal tail at one', () => {
  check('_xlfn.LOGNORM.DIST(1,Inputs!A2,1,TRUE)', 0.02275013194817921, 1e-15, {
    ref: 'A2',
    value: 0,
    after: 0.5,
  });
});
test('LOGNORM.DIST scales a lognormal density at one', () => {
  check('_xlfn.LOGNORM.DIST(Inputs!A1,2,1,FALSE)', Math.exp(-2) / Math.sqrt(2 * Math.PI), 1e-15);
});
test('LOGNORM.DIST uses text one as the observation', () => {
  check('_xlfn.LOGNORM.DIST("1",2,1,TRUE)', 0.02275013194817921, 1e-15);
});
test('LOGNORM.DIST reports the first argument error', () => {
  check('_xlfn.LOGNORM.DIST(#VALUE!,#N/A,1,TRUE)', '#VALUE!');
});
test('LOGNORM.INV exponentiates a negative normal quantile', () => {
  check('_xlfn.LOGNORM.INV(0.02275013194817921,Inputs!A1,1)', 1 / Math.E, 1e-14, {
    ref: 'A1',
    value: 2,
    after: 1,
  });
});
test('LOGNORM.INV uses a cell scale in the upper quantile', () => {
  check('_xlfn.LOGNORM.INV(0.9772498680518208,0,Inputs!A1)', Math.exp(2), 1e-13);
});
test('LOGNORM.INV returns an earlier probability error', () => {
  check('_xlfn.LOGNORM.INV(#VALUE!,#N/A,1)', '#VALUE!');
});
test('LOGNORM.INV converts a text mean before exponentiation', () => {
  check('_xlfn.LOGNORM.INV(0.5,"2",1)', Math.exp(2), 1e-14);
});
test('NORM.DIST saves a cumulative probability two deviations below the mean', () => {
  check('_xlfn.NORM.DIST(Inputs!H1,1,2,TRUE)', 0.02275013194817921, 1e-15, {
    ref: 'H1',
    value: 1,
    after: 0.5,
  });
});
test('NORM.DIST scales a density at the mean', () => {
  check('_xlfn.NORM.DIST(Inputs!H1,-3,2,FALSE)', 1 / (2 * Math.sqrt(2 * Math.PI)), 1e-15);
});
test('NORM.DIST accepts logical false as a numeric coordinate', () => {
  check('_xlfn.NORM.DIST(FALSE,4,2,TRUE)', 0.02275013194817921, 1e-15);
});
test('NORM.DIST uses the first explicit error before conversion', () => {
  check('_xlfn.NORM.DIST(#N/A,#VALUE!,1,TRUE)', '#N/A');
});
test('NORM.DIST refuses an ambiguous negative scale', () => {
  refuse('_xlfn.NORM.DIST(0,0,-0.5,TRUE)', 'NORM.DIST');
});
test('NORM.INV recovers a lower standardized position', () => {
  check('_xlfn.NORM.INV(0.02275013194817921,Inputs!A3,2)', -1, 1e-13, {
    ref: 'A3',
    value: 10,
    after: 6,
  });
});
test('NORM.INV uses a supplied scale for the upper tail', () => {
  check('_xlfn.NORM.INV(0.9772498680518208,3,Inputs!A2)', 7, 1e-13);
});
test('NORM.INV reads an integer scale from text', () => {
  check('_xlfn.NORM.INV(0.9772498680518208,3,"2")', 7, 1e-13);
});
test('NORM.INV keeps a probability error before later errors', () => {
  check('_xlfn.NORM.INV(#N/A,#VALUE!,1)', '#N/A');
});
test('NORM.S.DIST saves the upper cumulative probability at two', () => {
  check('_xlfn.NORM.S.DIST(Inputs!A2,TRUE)', 0.9772498680518208, 1e-15, {
    ref: 'A2',
    value: -2,
    after: 0.02275013194817921,
  });
});
test('NORM.S.DIST saves the standard density away from zero', () => {
  check('_xlfn.NORM.S.DIST(Inputs!A2,FALSE)', Math.exp(-2) / Math.sqrt(2 * Math.PI), 1e-15);
});
test('NORM.S.DIST preserves the first error', () => {
  check('_xlfn.NORM.S.DIST(#VALUE!,#N/A)', '#VALUE!');
});
test('NORM.S.INV recovers two from an upper probability', () => {
  check('_xlfn.NORM.S.INV(0.9772498680518208)', 2, 1e-13);
});
test('NORM.S.INV recovers the negative position from a cell expression', () => {
  check('_xlfn.NORM.S.INV(0.02275013194817921*Inputs!A1)', -2, 1e-13);
});
test('NORM.S.INV returns the error from the given cell', () => {
  check('_xlfn.NORM.S.INV(Inputs!I5)', '#VALUE!');
});
test('NORM.S.INV refuses the zero probability from logical false', () => {
  refuse('_xlfn.NORM.S.INV(FALSE)', 'NORM.S.INV');
});

// ECMA-376 Part 1, 18.17.7.230.
// The normal probability below -2 is 0.02275013194817921 to 16 significant digits.
test('NORMINV solves a lower tail two deviations below the mean', () => {
  check('NORMINV(0.02275013194817921,Inputs!A3,2)', -1, 1e-13, { ref: 'A3', value: 10, after: 6 });
});
test('NORMINV finds an upper tail two deviations above the mean', () => {
  check('NORMINV(0.9772498680518208,Inputs!A3,2)', 7, 1e-13);
});
test('NORMINV places the median at a negative mean', () => {
  check('NORMINV(0.5,-4,0.125)', -4);
});
test('NORMINV converts a scale from integer text', () => {
  check('NORMINV(0.9772498680518208,3,"2")', 7, 1e-13);
});
test('PHI saves the density at two deviations', () => {
  check('_xlfn.PHI(Inputs!A2)', Math.exp(-2) / Math.sqrt(2 * Math.PI), 1e-15, {
    ref: 'A2',
    value: 0,
    after: 1 / Math.sqrt(2 * Math.PI),
  });
});
test('PHI reads a negative coordinate from text', () => {
  check('_xlfn.PHI("-2")', Math.exp(-2) / Math.sqrt(2 * Math.PI), 1e-15);
});
test('PHI keeps a coordinate error', () => {
  check('_xlfn.PHI(Inputs!I5)', '#VALUE!');
});
test('PHI computes density for a negative cell coordinate', () => {
  check('_xlfn.PHI(Inputs!H2)', Math.exp(-0.5) / Math.sqrt(2 * Math.PI), 1e-15);
});
test('T.DIST uses the Cauchy density for one degree', () => {
  check('_xlfn.T.DIST(Inputs!A2,1,FALSE)', 1 / (5 * Math.PI), 1e-15, {
    ref: 'A2',
    value: 1,
    after: 1 / (2 * Math.PI),
  });
});
test('T.DIST integrates the Cauchy density to two', () => {
  check('_xlfn.T.DIST(Inputs!A2,1,TRUE)', 0.5 + Math.atan(2) / Math.PI, 1e-14);
});
test('T.DIST.2T adds the two equal Cauchy tails', () => {
  check('_xlfn.T.DIST.2T(Inputs!A2,1)', 1 - (2 * Math.atan(2)) / Math.PI, 1e-14, {
    ref: 'A2',
    value: 1,
    after: 0.5,
  });
});
test('T.DIST.2T truncates the degrees for an absolute tail', () => {
  check('_xlfn.T.DIST.2T(2,1.9)', 1 - (2 * Math.atan(2)) / Math.PI, 1e-14);
});
test('T.DIST.2T uses one degree of freedom from the input sheet', () => {
  check('_xlfn.T.DIST.2T(1,Inputs!A1)', 0.5, 1e-14);
});
test('T.DIST.RT returns the Cauchy probability above a negative position', () => {
  check('_xlfn.T.DIST.RT(-Inputs!A2,1)', 0.5 + Math.atan(2) / Math.PI, 1e-14, {
    ref: 'A2',
    value: 1,
    after: 0.75,
  });
});
test('T.DIST.RT truncates the degrees for one tail', () => {
  check('_xlfn.T.DIST.RT(2,1.9)', 0.5 - Math.atan(2) / Math.PI, 1e-14);
});
test('T.DIST.RT uses two referenced Cauchy arguments', () => {
  check('_xlfn.T.DIST.RT(Inputs!A1,Inputs!A1)', 0.25, 1e-14);
});
test('T.INV solves the lower Cauchy quantile', () => {
  check('_xlfn.T.INV(Inputs!M1,1)', -1 - Math.SQRT2, 1e-13, { ref: 'M1', value: 0.25, after: -1 });
});
test('T.INV solves the upper Cauchy quantile', () => {
  check('_xlfn.T.INV(1-Inputs!M1,1)', 1 + Math.SQRT2, 1e-13);
});
test('T.INV truncates fractional degrees before solving', () => {
  check('_xlfn.T.INV(0.125,1.9)', -1 - Math.SQRT2, 1e-13);
});
test('T.INV.2T solves the two sided Cauchy quantile', () => {
  check('_xlfn.T.INV.2T(Inputs!M2,1)', 1 + Math.SQRT2, 1e-13, { ref: 'M2', value: 0.5, after: 1 });
});
test('T.INV.2T truncates fractional degrees for the absolute quantile', () => {
  check('_xlfn.T.INV.2T(0.25,1.9)', 1 + Math.SQRT2, 1e-13);
});
test('T.INV.2T reads upper tail probability and degrees from cells', () => {
  check('_xlfn.T.INV.2T(Inputs!M3,Inputs!A1)', 1, 1e-13);
});
test('T.TEST uses the paired differences zero and two', () => {
  check('_xlfn.T.TEST(Inputs!A1:A2,{1;0},2,1)', 0.5, 1e-14);
});
test('T.TEST returns half the paired probability for one tail', () => {
  check('_xlfn.T.TEST({1;2},{1;0},1,1)', 0.25, 1e-14);
});
test('T.TEST truncates the tail count and test type', () => {
  check('_xlfn.T.TEST({1;2},{1;0},2.75,1.25)', 0.5, 1e-14);
});
test('Z.TEST uses a supplied deviation for a two deviation test', () => {
  check('_xlfn.Z.TEST(Inputs!A1:A4,0.5,2)', 0.02275013194817921, 1e-15, {
    ref: 'A1',
    value: -7,
    after: 0.5,
  });
});
test('Z.TEST estimates the deviation for a centered test', () => {
  check('_xlfn.Z.TEST(Inputs!H1:H5,1)', 0.5, 1e-15);
});
test('Z.TEST keeps a one sided upper probability', () => {
  check('_xlfn.Z.TEST({2;3;4;5},5.5,2)', 0.9772498680518208, 1e-15);
});
test('Z.TEST returns the comparison error before a later error', () => {
  check('_xlfn.Z.TEST(Inputs!A1:A4,#N/A,#VALUE!)', '#N/A');
});
test('Z.TEST refuses an ambiguous empty deviation', () => {
  refuse('_xlfn.Z.TEST(Inputs!H1:H5,1,)', 'Z.TEST');
});
test('Z.TEST converts a comparison mean from text', () => {
  check('_xlfn.Z.TEST(Inputs!H1:H5,"1",2)', 0.5, 1e-15);
});
