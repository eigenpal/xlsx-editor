/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.
test('BINOM.DIST adds the first three masses of six trials', () => {
  check('_xlfn.BINOM.DIST(Inputs!A2,6,0.5,TRUE)', 22 / 64, 1e-14, {
    ref: 'A2',
    value: 3,
    after: 42 / 64,
  });
});
test('BINOM.DIST truncates the supplied counts', () => {
  check('_xlfn.BINOM.DIST(2.9,6.1,0.5,FALSE)', 15 / 64, 1e-14);
});
test('BINOM.DIST uses a nonuniform probability from a cell', () => {
  check('_xlfn.BINOM.DIST(1,3,Inputs!M2,FALSE)', 27 / 64, 1e-14);
});
test('BINOM.DIST.RANGE sums the middle three counts of six trials', () => {
  check('_xlfn.BINOM.DIST.RANGE(6,Inputs!M3,2,4)', 50 / 64, 1e-14, {
    ref: 'M3',
    value: 0.25,
    after: 1890 / 4096,
  });
});
test('BINOM.DIST.RANGE takes one mass without a final count', () => {
  check('_xlfn.BINOM.DIST.RANGE(6,0.5,3)', 20 / 64, 1e-14);
});
test('BINOM.DIST.RANGE truncates both limits', () => {
  check('_xlfn.BINOM.DIST.RANGE(6,0.5,1.9,2.1)', 21 / 64, 1e-14);
});
test('BINOM.DIST.RANGE combines two adjacent terms from cell bounds', () => {
  check('_xlfn.BINOM.DIST.RANGE(6,0.5,Inputs!A3,Inputs!A4)', 35 / 64, 1e-14);
});
test('BINOM.DIST.RANGE refuses an empty last count', () => {
  refuse('_xlfn.BINOM.DIST.RANGE(6,0.5,3,)', 'BINOM.DIST.RANGE');
});
test('BINOM.INV returns the first count above an interior threshold', () => {
  check('_xlfn.BINOM.INV(6,0.5,Inputs!M2)', 2, 0, { ref: 'M2', value: 0.5, after: 3 });
});
test('BINOM.INV chooses the integer around the median', () => {
  check('_xlfn.BINOM.INV(Inputs!A5,Inputs!M3,0.51)', 3);
});
test('BINOM.INV reads a text count for the trials', () => {
  check('_xlfn.BINOM.INV("6",0.5,0.6)', 3);
});
test('HYPGEOM.DIST counts hands with at most one marked item', () => {
  check('_xlfn.HYPGEOM.DIST(1,3,Inputs!A4,10,TRUE)', 80 / 120, 1e-14, {
    ref: 'A4',
    value: 5,
    after: 60 / 120,
  });
});
test('HYPGEOM.DIST truncates a fractional sample size', () => {
  check('_xlfn.HYPGEOM.DIST(2,3.8,4,10,FALSE)', 36 / 120, 1e-14);
});
test('HYPGEOM.DIST reads the population from a cell', () => {
  check('_xlfn.HYPGEOM.DIST(1,3,4,Inputs!N1/10,FALSE)', 60 / 120, 1e-14);
});
test('NEGBINOM.DIST sums up to two failures before two successes', () => {
  check('_xlfn.NEGBINOM.DIST(Inputs!A2,2,0.5,TRUE)', 11 / 16, 1e-14, {
    ref: 'A2',
    value: 1,
    after: 0.5,
  });
});
test('NEGBINOM.DIST truncates a count before finding a mass', () => {
  check('_xlfn.NEGBINOM.DIST(1.9,2,0.25,FALSE)', 3 / 32, 1e-14);
});
test('NEGBINOM.DIST finds a single mass at a nonuniform rate', () => {
  check('_xlfn.NEGBINOM.DIST(2,2,Inputs!M2,FALSE)', 27 / 256, 1e-14);
});
test('PERMUTATIONA counts ordered selections with replacement', () => {
  check('_xlfn.PERMUTATIONA(Inputs!A3,4)', 81, 0, { ref: 'A3', value: 5, after: 625 });
});
test('PERMUTATIONA permits more positions than choices', () => {
  check('_xlfn.PERMUTATIONA(Inputs!A2,Inputs!A5)', 32);
});
test('PERMUTATIONA truncates fractional choices and positions', () => {
  check('_xlfn.PERMUTATIONA(3.9,3.1)', 27);
});
test('POISSON.DIST sums the first three event counts', () => {
  check('_xlfn.POISSON.DIST(2,Inputs!A2,TRUE)', 5 * Math.exp(-2), 1e-14, {
    ref: 'A2',
    value: 1,
    after: 2.5 / Math.E,
  });
});
test('POISSON.DIST finds the mass at three events', () => {
  check('_xlfn.POISSON.DIST(Inputs!A3,2,FALSE)', (4 * Math.exp(-2)) / 3, 1e-14);
});
