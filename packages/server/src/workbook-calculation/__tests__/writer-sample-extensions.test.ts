/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './numerical-inputs';
import { values } from './writer-samples';

test('The BETA.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.BETA.DIST(0.25,2,1,TRUE)', 0.0625, 1e-15, undefined, false, values);
});

test('The BETA.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.BETA.INV(0.25,2,1,2,6)', 4, 1e-13, undefined, false, values);
});

test('The EXPON.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.EXPON.DIST(3,0.5,TRUE)', 0.7768698398515702, 1e-15, undefined, false, values);
});

test('The GAMMA function calculates the stored formula in case 1', () => {
  check('_xlfn.GAMMA(6)', 120, 2e-13, undefined, false, values);
});

test('The GAMMA.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.GAMMA.DIST(3,1,2,TRUE)', 0.7768698398515702, 3e-15, undefined, false, values);
});

test('The GAMMA.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.GAMMA.INV(0.75,1,2)', 2.772588722239781, 1e-13, undefined, false, values);
});

test('The GAMMALN.PRECISE function calculates the stored formula in case 1', () => {
  check('_xlfn.GAMMALN.PRECISE(5)', 3.1780538303479458, 1e-14, undefined, false, values);
});

test('The WEIBULL.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.WEIBULL.DIST(2,2,4,TRUE)', 0.22119921692859512, 1e-15, undefined, false, values);
});

test('The BINOM.DIST function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.BINOM.DIST(Inputs!A2,4,0.5,FALSE)',
    0.375,
    4e-15,
    { ref: 'A2', value: 4, after: 0.0625 },
    false,
    values
  );
});

test('The BINOM.DIST.RANGE function calculates the stored formula in case 1', () => {
  check('_xlfn.BINOM.DIST.RANGE(5,0.5,1,3)', 0.78125, 4e-15, undefined, false, values);
});

test('The BINOM.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.BINOM.INV(4,0.5,0.8)', 3, 0, undefined, false, values);
});

test('The HYPGEOM.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.HYPGEOM.DIST(1,2,3,6,FALSE)', 0.6, 4e-15, undefined, false, values);
});

test('The NEGBINOM.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.NEGBINOM.DIST(2,3,0.5,FALSE)', 0.1875, 5e-15, undefined, false, values);
});

test('The PERMUTATIONA function calculates the stored formula in case 1', () => {
  check('_xlfn.PERMUTATIONA(3,Inputs!A2)', 9, 0, { ref: 'A2', value: 4, after: 81 }, false, values);
});

test('The POISSON.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.POISSON.DIST(1,2,TRUE)', 0.4060058497098381, 3e-15, undefined, false, values);
});

test('The F.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.F.DIST(3,2,2,TRUE)', 0.75, 5e-15, undefined, false, values);
});

test('The F.DIST.RT function calculates the stored formula in case 1', () => {
  check('_xlfn.F.DIST.RT(3,2,2)', 0.25, 5e-15, undefined, false, values);
});

test('The F.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.F.INV(0.75,2,2)', 3, 1e-13, undefined, false, values);
});

test('The F.INV.RT function calculates the stored formula in case 1', () => {
  check('_xlfn.F.INV.RT(0.25,2,2)', 3, 1e-13, undefined, false, values);
});

test('The F.TEST function calculates the stored formula in case 1', () => {
  check('_xlfn.F.TEST(Inputs!B1:B4,Inputs!B1:B4)', 1, 1e-14, undefined, false, values);
});

test('The CONFIDENCE.NORM function calculates the stored formula in case 1', () => {
  check('_xlfn.CONFIDENCE.NORM(0.31731050786291415,4,4)', 2, 2e-14, undefined, false, values);
});

test('The CONFIDENCE.T function calculates the stored formula in case 1', () => {
  check('_xlfn.CONFIDENCE.T(0.5,2,2)', 1.4142135623730951, 3e-14, undefined, false, values);
});

test('The GAUSS function calculates the stored formula in case 1', () => {
  check('_xlfn.GAUSS(1)', 0.3413447460685429, 2e-15, undefined, false, values);
});

test('The LOGNORM.DIST function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.LOGNORM.DIST(1,0,Inputs!A2,FALSE)',
    0.19947114020071635,
    1e-15,
    { ref: 'A2', value: 4, after: 0.09973557010035818 },
    false,
    values
  );
});

test('The LOGNORM.INV function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.LOGNORM.INV(0.5,Inputs!A2,1)',
    7.38905609893065,
    2e-13,
    { ref: 'A2', value: 4, after: 54.598150033144236 },
    false,
    values
  );
});

test('The NORM.DIST function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.NORM.DIST(Inputs!A2,2,2,TRUE)',
    0.5,
    2e-15,
    { ref: 'A2', value: 4, after: 0.8413447460685429 },
    false,
    values
  );
});

test('The NORM.INV function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.NORM.INV(0.8413447460685429,Inputs!A2,2)',
    4,
    1e-14,
    { ref: 'A2', value: 4, after: 6 },
    false,
    values
  );
});

test('The NORM.S.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.NORM.S.DIST(-1,TRUE)', 0.15865525393145705, 2e-15, undefined, false, values);
});

test('The NORM.S.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.NORM.S.INV(0.15865525393145705)', -1, 3e-15, undefined, false, values);
});

test('The PHI function calculates the stored formula in case 1', () => {
  check('_xlfn.PHI(1)', 0.24197072451914337, 1e-15, undefined, false, values);
});

test('The Z.TEST function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.Z.TEST(Inputs!A1:A4,2.5,1)',
    0.5,
    2e-15,
    { ref: 'A2', value: 4, after: 0.15865525393145705 },
    false,
    values
  );
});

test('The MODE.MULT function calculates the stored formula in case 1', () => {
  check('INDEX(_xlfn.MODE.MULT(8,3,8,3,2),2,1)', 3, 0, undefined, false, values);
});

test('The MODE.SNGL function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.MODE.SNGL(Inputs!A1:A4,Inputs!A2)',
    2,
    0,
    { ref: 'A2', value: 4, after: 4 },
    false,
    values
  );
});

test('The PERCENTILE.EXC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.PERCENTILE.EXC(Inputs!A1:A4,0.5)',
    2.5,
    0,
    { ref: 'A2', value: 4, after: 3.5 },
    false,
    values
  );
});

test('The PERCENTILE.INC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.PERCENTILE.INC(Inputs!A1:A4,0.25)',
    1.75,
    0,
    { ref: 'A2', value: 4, after: 2.5 },
    false,
    values
  );
});

test('The PERCENTRANK.EXC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.PERCENTRANK.EXC(Inputs!A1:A4,3)',
    0.6,
    0,
    { ref: 'A2', value: 4, after: 0.4 },
    false,
    values
  );
});

test('The PERCENTRANK.INC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.PERCENTRANK.INC(Inputs!A1:A4,3)',
    0.666,
    0,
    { ref: 'A2', value: 4, after: 0.333 },
    false,
    values
  );
});

test('The QUARTILE.EXC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.QUARTILE.EXC(Inputs!A1:A4,1)',
    1.25,
    0,
    { ref: 'A2', value: 4, after: 1.5 },
    false,
    values
  );
});

test('The QUARTILE.INC function calculates the stored formula in case 1', () => {
  check(
    '_xlfn.QUARTILE.INC(Inputs!A1:A4,3)',
    3.25,
    0,
    { ref: 'A2', value: 4, after: 4 },
    false,
    values
  );
});

test('The RANK.AVG function calculates the stored formula in case 1', () => {
  check('_xlfn.RANK.AVG(4,Inputs!A1:A4)', 1, 0, { ref: 'A2', value: 4, after: 1.5 }, false, values);
});

test('The RANK.EQ function calculates the stored formula in case 1', () => {
  check('_xlfn.RANK.EQ(3,Inputs!A1:A4,1)', 3, 0, { ref: 'A2', value: 4, after: 2 }, false, values);
});

test('The CHISQ.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.CHISQ.DIST(3,2,TRUE)', 0.7768698398515702, 4e-15, undefined, false, values);
});

test('The CHISQ.DIST.RT function calculates the stored formula in case 1', () => {
  check('_xlfn.CHISQ.DIST.RT(3,2)', 0.22313016014842982, 4e-15, undefined, false, values);
});

test('The CHISQ.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.CHISQ.INV(0.75,2)', 2.772588722239781, 2e-13, undefined, false, values);
});

test('The CHISQ.INV.RT function calculates the stored formula in case 1', () => {
  check('_xlfn.CHISQ.INV.RT(0.25,2)', 2.772588722239781, 2e-13, undefined, false, values);
});

test('The CHISQ.TEST function calculates the stored formula in case 1', () => {
  check('_xlfn.CHISQ.TEST(Inputs!B1:B3,Inputs!B1:B3)', 1, 0, undefined, false, values);
});

test('The T.DIST function calculates the stored formula in case 1', () => {
  check('_xlfn.T.DIST(-1,1,TRUE)', 0.25, 5e-15, undefined, false, values);
});

test('The T.DIST.2T function calculates the stored formula in case 1', () => {
  check('_xlfn.T.DIST.2T(1,1)', 0.5, 5e-15, undefined, false, values);
});

test('The T.DIST.RT function calculates the stored formula in case 1', () => {
  check('_xlfn.T.DIST.RT(1,1)', 0.25, 5e-15, undefined, false, values);
});

test('The T.INV function calculates the stored formula in case 1', () => {
  check('_xlfn.T.INV(0.75,1)', 1, 2e-13, undefined, false, values);
});

test('The T.INV.2T function calculates the stored formula in case 1', () => {
  check('_xlfn.T.INV.2T(0.5,1)', 1, 2e-13, undefined, false, values);
});

test('The T.TEST function calculates the stored formula in case 1', () => {
  check('_xlfn.T.TEST(Inputs!B1:B4,Inputs!B1:B4,2,2)', 1, 2e-15, undefined, false, values);
});

test('The BETA.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.BETA.DIST(3,2,1,FALSE,2,6)', 0.125, 2e-15, undefined, false, values);
});

test('The BETA.DIST function handles the boundary input in case 2', () => {
  check('_xlfn.BETA.DIST(1,1,1,TRUE,,2)', 0.5, 2e-15, undefined, false, values);
});

test('The BETA.INV function handles the boundary input in case 1', () => {
  check('_xlfn.BETA.INV(0.75,1,2)', 0.5, 1e-14, undefined, false, values);
});

test('The BETA.INV function handles the boundary input in case 2', () => {
  check('_xlfn.BETA.INV(0.25,2,1,,4)', 2, 1e-13, undefined, false, values);
});

test('The EXPON.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.EXPON.DIST(3,0.5,FALSE)', 0.11156508007421491, 1e-15, undefined, false, values);
});

test('The GAMMA function handles the boundary input in case 1', () => {
  check('_xlfn.GAMMA(0.5)', 1.7724538509055159, 5e-15, undefined, false, values);
});

test('The GAMMA function handles the boundary input in case 2', () => {
  check('_xlfn.GAMMA(-0.5)', -3.5449077018110318, 1e-14, undefined, false, values);
});

test('The GAMMA.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.GAMMA.DIST(3,1,2,FALSE)', 0.11156508007421491, 3e-15, undefined, false, values);
});

test('The GAMMA.INV function handles the boundary input in case 1', () => {
  check('_xlfn.GAMMA.INV(0,2,3)', 0, 0, undefined, false, values);
});

test('The GAMMALN.PRECISE function handles the boundary input in case 1', () => {
  check('_xlfn.GAMMALN.PRECISE(1)', 0, 5e-15, undefined, false, values);
});

test('The WEIBULL.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.WEIBULL.DIST(2,2,4,FALSE)', 0.19470019576785122, 3e-15, undefined, false, values);
});

test('The BINOM.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.BINOM.DIST(2,4,0.5,TRUE)', 0.6875, 1e-15, undefined, false, values);
});

test('The BINOM.DIST.RANGE function handles the boundary input in case 1', () => {
  check('_xlfn.BINOM.DIST.RANGE(5,0.5,2)', 0.3125, 1e-15, undefined, false, values);
});

test('The BINOM.INV function handles the boundary input in case 1', () => {
  check('_xlfn.BINOM.INV(4,0.5,0)', 0, 0, undefined, false, values);
});

test('The HYPGEOM.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.HYPGEOM.DIST(1,2,3,6,TRUE)', 0.8, 3e-15, undefined, false, values);
});

test('The NEGBINOM.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.NEGBINOM.DIST(2,3,0.5,TRUE)', 0.5, 4e-15, undefined, false, values);
});

test('The PERMUTATIONA function handles the boundary input in case 1', () => {
  check('_xlfn.PERMUTATIONA(2,5)', 32, 0, undefined, false, values);
});

test('The POISSON.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.POISSON.DIST(1,2,FALSE)', 0.2706705664732254, 2e-15, undefined, false, values);
});

test('The CHISQ.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.CHISQ.DIST(3,2,FALSE)', 0.11156508007421491, 3e-15, undefined, false, values);
});

test('The CHISQ.DIST.RT function handles the boundary input in case 1', () => {
  check('_xlfn.CHISQ.DIST.RT(0,2)', 1, 0, undefined, false, values);
});

test('The CHISQ.INV function handles the boundary input in case 1', () => {
  check('_xlfn.CHISQ.INV(0.25,2)', 0.5753641449035618, 5e-14, undefined, false, values);
});

test('The CHISQ.INV.RT function handles the boundary input in case 1', () => {
  check('_xlfn.CHISQ.INV.RT(0.75,2)', 0.5753641449035618, 5e-14, undefined, false, values);
});

test('The F.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.F.DIST(3,2,2,FALSE)', 0.0625, 3e-15, undefined, false, values);
});

test('The F.DIST.RT function handles the boundary input in case 1', () => {
  check('_xlfn.F.DIST.RT(0,2,2)', 1, 0, undefined, false, values);
});

test('The F.INV function handles the boundary input in case 1', () => {
  check('_xlfn.F.INV(0,2,2)', 0, 0, undefined, false, values);
});

test('The F.INV.RT function handles the boundary input in case 1', () => {
  check('_xlfn.F.INV.RT(1,2,2)', 0, 0, undefined, false, values);
});

test('The F.TEST function handles the boundary input in case 1', () => {
  check('_xlfn.F.TEST(Inputs!A1:A3,Inputs!B1:B3)', 0.4, 1e-14, undefined, false, values);
});

test('The T.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.T.DIST(1,1,FALSE)', 0.15915494309189535, 3e-15, undefined, false, values);
});

test('The T.DIST.RT function handles the boundary input in case 1', () => {
  check('_xlfn.T.DIST.RT(-1,1)', 0.75, 4e-15, undefined, false, values);
});

test('The T.DIST.2T function handles the boundary input in case 1', () => {
  check('_xlfn.T.DIST.2T(0,1)', 1, 0, undefined, false, values);
});

test('The T.INV function handles the boundary input in case 1', () => {
  check('_xlfn.T.INV(0.25,1)', -1, 1e-13, undefined, false, values);
});

test('The T.INV.2T function handles the boundary input in case 1', () => {
  check('_xlfn.T.INV.2T(0.5,2)', 0.816496580927726, 1e-13, undefined, false, values);
});

test('The T.TEST function handles the boundary input in case 1', () => {
  check('_xlfn.T.TEST(Inputs!A1:A4,Inputs!C1:C4,2,1)', 1, 1e-14, undefined, false, values);
});

test('The T.TEST function handles the boundary input in case 2', () => {
  check('_xlfn.T.TEST(Inputs!A1:A4,Inputs!C1:C4,1,2)', 0.5, 1e-14, undefined, false, values);
});

test('The NORM.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.NORM.DIST(2,2,2,FALSE)', 0.19947114020071635, 1e-15, undefined, false, values);
});

test('The NORM.INV function handles the boundary input in case 1', () => {
  check('_xlfn.NORM.INV(0.5,7,3)', 7, 1e-15, undefined, false, values);
});

test('The NORM.S.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.NORM.S.DIST(1,FALSE)', 0.24197072451914337, 1e-15, undefined, false, values);
});

test('The NORM.S.INV function handles the boundary input in case 1', () => {
  check('_xlfn.NORM.S.INV(0.5)', 0, 0, undefined, false, values);
});

test('The LOGNORM.DIST function handles the boundary input in case 1', () => {
  check('_xlfn.LOGNORM.DIST(1,0,2,TRUE)', 0.5, 1e-15, undefined, false, values);
});

test('The LOGNORM.INV function handles the boundary input in case 1', () => {
  check('_xlfn.LOGNORM.INV(0.5,0,2)', 1, 1e-15, undefined, false, values);
});

test('The PHI function handles the boundary input in case 1', () => {
  check('_xlfn.PHI(0)', 0.3989422804014327, 1e-15, undefined, false, values);
});

test('The GAUSS function handles the boundary input in case 1', () => {
  check('_xlfn.GAUSS(-1)', -0.3413447460685429, 2e-15, undefined, false, values);
});

test('The Z.TEST function handles the boundary input in case 1', () => {
  check('_xlfn.Z.TEST(Inputs!A1:A4,2.5)', 0.5, 2e-15, undefined, false, values);
});

test('The CONFIDENCE.NORM function handles the boundary input in case 1', () => {
  check('_xlfn.CONFIDENCE.NORM(0.31731050786291415,2,1)', 2, 1e-14, undefined, false, values);
});

test('The CONFIDENCE.T function handles the boundary input in case 1', () => {
  check('_xlfn.CONFIDENCE.T(0.5,3,3)', 1.4142135623730951, 5e-14, undefined, false, values);
});

test('The BETA.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.BETA.DIST(-1,1,1,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The BETA.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.BETA.INV(0,2,2)', '#NUM!', 0, undefined, false, values);
});

test('The GAMMA.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.GAMMA.DIST(1,-1,1,FALSE)', '#NUM!', 0, undefined, false, values);
});

test('The GAMMA.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.GAMMA.INV(-1,1,2)', '#NUM!', 0, undefined, false, values);
});

test('The GAMMALN.PRECISE function reports the invalid argument in case 1', () => {
  check('_xlfn.GAMMALN.PRECISE(-1)', '#NUM!', 0, undefined, false, values);
});

test('The EXPON.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.EXPON.DIST(-1,1,FALSE)', '#NUM!', 0, undefined, false, values);
});

test('The WEIBULL.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.WEIBULL.DIST(-1,1,1,FALSE)', '#NUM!', 0, undefined, false, values);
});

test('The BINOM.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.BINOM.DIST(5,4,0.5,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The BINOM.DIST.RANGE function reports the invalid argument in case 1', () => {
  check('_xlfn.BINOM.DIST.RANGE(3,0.5,2,1)', '#NUM!', 0, undefined, false, values);
});

test('The BINOM.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.BINOM.INV(3,0.5,-1)', '#NUM!', 0, undefined, false, values);
});

test('The HYPGEOM.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.HYPGEOM.DIST(2,1,2,3,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The NEGBINOM.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.NEGBINOM.DIST(1,0,0.5,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The PERMUTATIONA function reports the invalid argument in case 1', () => {
  check('_xlfn.PERMUTATIONA(-2,3)', '#NUM!', 0, undefined, false, values);
});

test('The POISSON.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.POISSON.DIST(3,0,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The CHISQ.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.CHISQ.DIST(-1,2,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The CHISQ.DIST.RT function reports the invalid argument in case 1', () => {
  check('_xlfn.CHISQ.DIST.RT(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The CHISQ.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.CHISQ.INV(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The CHISQ.INV.RT function reports the invalid argument in case 1', () => {
  check('_xlfn.CHISQ.INV.RT(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The T.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.T.DIST(1,0,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The T.DIST.RT function reports the invalid argument in case 1', () => {
  check('_xlfn.T.DIST.RT(1,0)', '#NUM!', 0, undefined, false, values);
});

test('The T.DIST.2T function reports the invalid argument in case 1', () => {
  check('_xlfn.T.DIST.2T(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The T.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.T.INV(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The T.INV.2T function reports the invalid argument in case 1', () => {
  check('_xlfn.T.INV.2T(-1,2)', '#NUM!', 0, undefined, false, values);
});

test('The T.TEST function reports the invalid argument in case 1', () => {
  check('_xlfn.T.TEST(Inputs!A1:A4,Inputs!B1:B4,3,2)', '#NUM!', 0, undefined, false, values);
});

test('The F.DIST function reports the invalid argument in case 1', () => {
  check('_xlfn.F.DIST(-1,2,2,TRUE)', '#NUM!', 0, undefined, false, values);
});

test('The F.DIST.RT function reports the invalid argument in case 1', () => {
  check('_xlfn.F.DIST.RT(-1,2,2)', '#NUM!', 0, undefined, false, values);
});

test('The F.INV function reports the invalid argument in case 1', () => {
  check('_xlfn.F.INV(2,2,2)', '#NUM!', 0, undefined, false, values);
});

test('The F.INV.RT function reports the invalid argument in case 1', () => {
  check('_xlfn.F.INV.RT(2,2,2)', '#NUM!', 0, undefined, false, values);
});

test('The CHISQ.TEST function reports the invalid argument in case 1', () => {
  check('_xlfn.CHISQ.TEST(Inputs!A1:A3,Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

test('The MODE.SNGL function handles the boundary input in case 1', () => {
  check('_xlfn.MODE.SNGL(7,3,3,7)', 7, 0, undefined, false, values);
});

test('The PERCENTILE.EXC function handles the boundary input in case 1', () => {
  check('_xlfn.PERCENTILE.EXC(Inputs!A1:A4,0.2)', 1, 0, undefined, false, values);
});

test('The PERCENTILE.INC function handles the boundary input in case 1', () => {
  check('_xlfn.PERCENTILE.INC(Inputs!A1:A4,1)', 4, 0, undefined, false, values);
});

test('The PERCENTRANK.EXC function handles the boundary input in case 1', () => {
  check('_xlfn.PERCENTRANK.EXC(Inputs!A1:A4,1.5,4)', 0.3, 0, undefined, false, values);
});

test('The PERCENTRANK.INC function handles the boundary input in case 1', () => {
  check('_xlfn.PERCENTRANK.INC(Inputs!A1:A4,2.5,4)', 0.5, 0, undefined, false, values);
});

test('The QUARTILE.EXC function handles the boundary input in case 1', () => {
  check('_xlfn.QUARTILE.EXC(Inputs!A1:A4,2)', 2.5, 0, undefined, false, values);
});

test('The QUARTILE.INC function handles the boundary input in case 1', () => {
  check('_xlfn.QUARTILE.INC(Inputs!A1:A4,4)', 4, 0, undefined, false, values);
});

test('The RANK.AVG function handles the boundary input in case 1', () => {
  check('_xlfn.RANK.AVG(2,Inputs!A1:A4,1)', 2, 0, undefined, false, values);
});

test('The RANK.EQ function handles the boundary input in case 1', () => {
  check('_xlfn.RANK.EQ(2,Inputs!A1:A4)', 3, 0, undefined, false, values);
});

test('The MODE.MULT function uses the supplied array in case 1', () => {
  check('SUM(_xlfn.MODE.MULT(9,4,9,4))', 13, 0, undefined, false, values);
});

test('The MODE.MULT function reports the invalid argument in case 1', () => {
  check('SUM(_xlfn.MODE.MULT(Inputs!A1:A4))', '#N/A', 0, undefined, false, values);
});

test('The MODE.SNGL function reports the invalid argument in case 1', () => {
  check('_xlfn.MODE.SNGL(Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

test('The PERCENTILE.EXC function reports the invalid argument in case 1', () => {
  check('_xlfn.PERCENTILE.EXC(Inputs!A1:A4,0)', '#NUM!', 0, undefined, false, values);
});

test('The PERCENTILE.INC function reports the invalid argument in case 1', () => {
  check('_xlfn.PERCENTILE.INC(Inputs!A1:A4,1.1)', '#NUM!', 0, undefined, false, values);
});

test('The QUARTILE.EXC function reports the invalid argument in case 1', () => {
  check('_xlfn.QUARTILE.EXC(Inputs!A1:A4,4)', '#NUM!', 0, undefined, false, values);
});

test('The QUARTILE.INC function reports the invalid argument in case 1', () => {
  check('_xlfn.QUARTILE.INC(Inputs!A1:A4,5)', '#NUM!', 0, undefined, false, values);
});

test('The PERCENTRANK.INC function reports the invalid argument in case 1', () => {
  check('_xlfn.PERCENTRANK.INC(Inputs!A1:A4,2,0)', '#NUM!', 0, undefined, false, values);
});

test('The PERCENTRANK.EXC function reports the invalid argument in case 1', () => {
  check('_xlfn.PERCENTRANK.EXC(Inputs!A1:A4,2,0)', '#NUM!', 0, undefined, false, values);
});

test('The RANK.AVG function reports the invalid argument in case 1', () => {
  check('_xlfn.RANK.AVG(9,Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

test('The RANK.EQ function reports the invalid argument in case 1', () => {
  check('_xlfn.RANK.EQ(9,Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

test('The POISSON.DIST function converts the argument in case 1', () => {
  check('_xlfn.POISSON.DIST(1.8,2,0)', 0.2706705664732254, 3e-15, undefined, false, values);
});

test('The NORM.S.DIST function converts the argument in case 1', () => {
  check('_xlfn.NORM.S.DIST(0,1)', 0.5, 0, undefined, false, values);
});

test('The T.DIST function converts the argument in case 1', () => {
  check('_xlfn.T.DIST(1,1.8,1)', 0.75, 5e-15, undefined, false, values);
});

test('The MODE.MULT function uses the supplied array in case 2', () => {
  check('INDEX(_xlfn.MODE.MULT(2,2,3,3),1,1)', 2, 0, undefined, false, values);
});

test('The MODE.MULT function uses the supplied array in case 3', () => {
  check('INDEX(_xlfn.MODE.MULT(2,2,3,3),2,1)', 3, 0, undefined, false, values);
});
