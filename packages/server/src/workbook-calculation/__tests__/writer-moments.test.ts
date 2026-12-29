/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.

// ECMA-376 Part 1, 18.17.7.17.
test('AVEDEV averages the absolute deviations of a centered series', () => {
  check('AVEDEV(Inputs!Q1:Q5)', 8 / 5, 1e-14, { ref: 'Q3', value: 8, after: 12 / 5 });
});
test('AVEDEV includes direct logical and text arguments', () => {
  check('AVEDEV(TRUE,"3",5)', 4 / 3, 1e-14);
});
test('AVEDEV skips a missing position in a reference', () => {
  check('AVEDEV(Inputs!P1:P5)', 2.75, 1e-14);
});
test('AVEDEV returns the first input error', () => {
  check('AVEDEV(1,#N/A,#VALUE!)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.89.
test('DEVSQ sums the squared deviations of a centered series', () => {
  check('DEVSQ(Inputs!Q1:Q5)', 14, 1e-14, { ref: 'Q3', value: 8, after: 54 });
});
test('DEVSQ includes direct numeric text and a logical value', () => {
  check('DEVSQ(TRUE,"3",5)', 8);
});
test('DEVSQ returns the first input error', () => {
  check('DEVSQ(1,#VALUE!,#N/A)', '#VALUE!');
});

// ECMA-376 Part 1, 18.17.7.122.
test('FISHER saves a transformed correlation', () => {
  check('FISHER(Inputs!M3)', Math.log(3) / 2, 1e-15, {
    ref: 'M3',
    value: -0.5,
    after: -Math.log(3) / 2,
  });
});
test('FISHER rejects the lower endpoint', () => {
  check('FISHER(-1)', '#NUM!');
});
test('FISHER accepts a zero from logical false', () => {
  check('FISHER(FALSE)', 0);
});
test('FISHER uses a negative referenced correlation', () => {
  check('FISHER(-Inputs!M3)', -Math.log(3) / 2, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.123.
test('FISHERINV returns a negative correlation for a negative input', () => {
  check('FISHERINV(Inputs!H2)', (1 - Math.exp(2)) / (1 + Math.exp(2)), 1e-15, {
    ref: 'H2',
    value: 1,
    after: (Math.exp(2) - 1) / (Math.exp(2) + 1),
  });
});
test('FISHERINV uses zero from an absent cell', () => {
  check('FISHERINV(Inputs!Z1)', 0);
});
test('FISHERINV propagates the error from a numeric argument', () => {
  check('FISHERINV(Inputs!I4)', '#N/A');
});
test('FISHERINV uses a positive referenced coordinate', () => {
  check('FISHERINV(Inputs!A1)', (Math.exp(2) - 1) / (Math.exp(2) + 1), 1e-15);
});

// ECMA-376 Part 1, 18.17.7.135.
test('GEOMEAN averages powers of two geometrically', () => {
  check('GEOMEAN(Inputs!O1:O5)', 16, 1e-13, { ref: 'O5', value: 2, after: 8 });
});
test('GEOMEAN counts a direct logical and numeric text as factors', () => {
  check('GEOMEAN(TRUE,"8",8)', 4, 1e-14);
});
test('GEOMEAN ignores logical entries within an array', () => {
  check('GEOMEAN({4,TRUE,16})', 8, 1e-14);
});
test('GEOMEAN recovers a finite result from large positive values', () => {
  check('GEOMEAN({1E200,1E200,1E-200,1E-200})', 1, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.139.
test('HARMEAN averages the reciprocals of powers of two', () => {
  check('HARMEAN(Inputs!O1:O5)', 320 / 31, 1e-13, { ref: 'O5', value: 32, after: 10 });
});
test('HARMEAN counts a direct logical and numeric text in the reciprocal sum', () => {
  check('HARMEAN(TRUE,"2",2)', 1.5, 1e-14);
});
test('HARMEAN skips logical entries in an array', () => {
  check('HARMEAN({2,FALSE,6})', 3, 1e-14);
});
test('HARMEAN preserves a single positive number', () => {
  check('HARMEAN(7)', 7, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.188.
test('KURT uses a nonzero fourth moment on centered values', () => {
  check('KURT(Inputs!Q1:Q5)', -142 / 49, 1e-14);
});
test('KURT keeps the excess kurtosis after an integer translation', () => {
  check('KURT({12,9,8,9,12})', -142 / 49, 1e-14);
});
test('KURT counts a direct logical and numeric text in a symmetric sample', () => {
  check('KURT(FALSE,"1",2,3,4)', -1.2, 1e-14);
});
test('KURT refuses fewer than four numbers', () => {
  refuse('KURT(1,2,3)', 'KURT');
});
test('KURT preserves an earlier error in the sample', () => {
  check('KURT(1,2,3,#N/A,#VALUE!)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.250.
test('PERMUT saves the ordered choices of three items', () => {
  check('PERMUT(Inputs!A5,3)', 60, 0, { ref: 'A5', value: 6, after: 120 });
});
test('PERMUT truncates both arguments', () => {
  check('PERMUT(6.9,3.8)', 120);
});
test('PERMUT refuses a product that can be one of two integers', () => {
  refuse('PERMUT(4.35*100,1)', 'PERMUT');
});
test('PERMUT allows an empty selection from an empty set', () => {
  check('PERMUT(0,0)', 1);
});
test('PERMUT selects all items in the range count', () => {
  check('PERMUT(Inputs!A4,Inputs!A4)', 24);
});

// ECMA-376 Part 1, 18.17.7.260.
test('PROB saves the mass in a closed interval', () => {
  check('PROB(Inputs!A1:A4,Inputs!F1:F4,2,3)', 0.625, 0, { ref: 'A2', value: 4, after: 0.375 });
});
test('PROB sums mass only at the given lower bound', () => {
  check('PROB(Inputs!A1:A4,Inputs!F1:F4,3)', 0.375);
});
test('PROB combines mass from repeated values', () => {
  check('PROB({1;1;2;3},Inputs!F1:F4,1)', 0.375);
});
test('PROB returns zero beyond the largest coordinate', () => {
  check('PROB(Inputs!A1:A4,Inputs!F1:F4,5,6)', 0);
});
test('PROB accepts decimals whose doubles add to less than one', () => {
  check('PROB({1,2,3},{0.35,0.57,0.08},1)', 0.35);
});
test('PROB converts a numeric text bound', () => {
  check('PROB(Inputs!A1:A4,Inputs!F1:F4,"2",3)', 0.625);
});
test('PROB refuses an empty upper limit', () => {
  refuse('PROB(Inputs!A1:A4,Inputs!F1:F4,3,)', 'PROB');
});

// ECMA-376 Part 1, 18.17.7.292.
test('SKEW saves the signed sample asymmetry', () => {
  check('SKEW(Inputs!Q1:Q5)', 2.5 / Math.pow(3.5, 1.5), 1e-14);
});
test('SKEW changes sign under reflection', () => {
  check('SKEW({-2,1,2,1,-2})', -2.5 / Math.pow(3.5, 1.5), 1e-14);
});
test('SKEW includes logical and integer text in a symmetric sample', () => {
  check('SKEW(FALSE,"1",2)', 0);
});
test('SKEW keeps the earlier input error', () => {
  check('SKEW(1,2,#VALUE!,#N/A)', '#VALUE!');
});
test('SKEW.P saves the signed population asymmetry', () => {
  check('_xlfn.SKEW.P(Inputs!Q1:Q5)', 1.2 / Math.pow(2.8, 1.5), 1e-14);
});
test('SKEW.P changes sign on a reflected population', () => {
  check('_xlfn.SKEW.P({-2,1,2,1,-2})', -1.2 / Math.pow(2.8, 1.5), 1e-14);
});
test('SKEW.P counts a direct logical and numeric text', () => {
  check('_xlfn.SKEW.P(FALSE,"1",2)', 0);
});
test('SKEW.P keeps the first argument error', () => {
  check('_xlfn.SKEW.P(1,2,#N/A,#VALUE!)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.298.
test('STANDARDIZE normalizes a measurement below the mean', () => {
  check('STANDARDIZE(Inputs!A1,3,0.5)', -4, 0, { ref: 'A1', value: 5, after: 4 });
});
test('STANDARDIZE reads a missing mean as zero', () => {
  check('STANDARDIZE(3,Inputs!Z1,0.5)', 6);
});
test('STANDARDIZE reads the scale from a cell', () => {
  check('STANDARDIZE(5,3,Inputs!M2)', 8);
});
test('STANDARDIZE returns zero at the mean', () => {
  check('STANDARDIZE(3,3,0.125)', 0);
});
test('STDEV.P saves the square root of the population variance', () => {
  check('_xlfn.STDEV.P(Inputs!Q1:Q5)', Math.sqrt(2.8), 1e-14, {
    ref: 'Q3',
    value: 8,
    after: Math.sqrt(10.8),
  });
});
test('STDEV.P counts two direct logical values', () => {
  check('_xlfn.STDEV.P(TRUE,FALSE,2)', Math.sqrt(2 / 3), 1e-14);
});
test('STDEV.P ignores text and logical values inside the reference', () => {
  check('_xlfn.STDEV.P(Inputs!I1:I3,1,3)', 1, 1e-14);
});
test('STDEV.P refuses an error inside the reference', () => {
  refuse('_xlfn.STDEV.P(Inputs!I1:I5,1,3)', 'STDEV.P');
});
test('STDEV.P rejects a range with no observations', () => {
  check('_xlfn.STDEV.P(Inputs!Z1:Z3)', '#DIV/0!');
});
test('STDEV.S saves the square root of the sample variance', () => {
  check('_xlfn.STDEV.S(Inputs!Q1:Q5)', Math.sqrt(3.5), 1e-14, {
    ref: 'Q3',
    value: 8,
    after: Math.sqrt(13.5),
  });
});
test('STDEV.S counts two direct logical values', () => {
  check('_xlfn.STDEV.S(TRUE,FALSE,2)', Math.sqrt(1), 1e-14);
});
test('STDEV.S ignores text and logical values inside the reference', () => {
  check('_xlfn.STDEV.S(Inputs!I1:I3,1,3)', Math.SQRT2, 1e-14);
});
test('STDEV.S refuses an error inside the reference', () => {
  refuse('_xlfn.STDEV.S(Inputs!I1:I5,1,3)', 'STDEV.S');
});

// ECMA-376 Part 1, 18.17.7.300.
test('STDEVA saves the sample deviation of a centered series', () => {
  check('STDEVA(Inputs!Q1:Q5)', Math.sqrt(3.5), 1e-14, {
    ref: 'Q3',
    value: 8,
    after: Math.sqrt(13.5),
  });
});
test('STDEVA counts two direct logical values', () => {
  check('STDEVA(TRUE,FALSE,2)', Math.sqrt(1), 1e-14);
});
test('STDEVA counts logical values in the reference and skips a missing cell', () => {
  check('STDEVA(Inputs!I2:I3,Inputs!Z1)', Math.SQRT1_2, 1e-14);
});
test('STDEVA refuses text in the reference', () => {
  refuse('STDEVA(Inputs!I1:I3)', 'STDEVA');
});
test('STDEVA returns zero for repeated values', () => {
  check('STDEVA(Inputs!C1:C2)', 0, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.302.
test('STDEVPA saves the population deviation of a centered series', () => {
  check('STDEVPA(Inputs!Q1:Q5)', Math.sqrt(2.8), 1e-14, {
    ref: 'Q3',
    value: 8,
    after: Math.sqrt(10.8),
  });
});
test('STDEVPA counts two direct logical values', () => {
  check('STDEVPA(TRUE,FALSE,2)', Math.sqrt(2 / 3), 1e-14);
});
test('STDEVPA counts logical values in the reference and skips a missing cell', () => {
  check('STDEVPA(Inputs!I2:I3,Inputs!Z1)', 0.5, 1e-14);
});
test('STDEVPA refuses text in the reference', () => {
  refuse('STDEVPA(Inputs!I1:I3)', 'STDEVPA');
});
test('STDEVPA rejects a range with no observations', () => {
  check('STDEVPA(Inputs!Z1:Z3)', '#DIV/0!');
});
test('VAR.P saves variance with the population divisor', () => {
  check('_xlfn.VAR.P(Inputs!Q1:Q5)', 2.8, 1e-14, { ref: 'Q3', value: 8, after: 10.8 });
});
test('VAR.P counts two direct logical values', () => {
  check('_xlfn.VAR.P(TRUE,FALSE,2)', 2 / 3, 1e-14);
});
test('VAR.P ignores text and logical values inside the reference', () => {
  check('_xlfn.VAR.P(Inputs!I1:I3,1,3)', 1, 1e-14);
});
test('VAR.P refuses an error inside the reference', () => {
  refuse('_xlfn.VAR.P(Inputs!I1:I5,1,3)', 'VAR.P');
});
test('VAR.P rejects a range with no observations', () => {
  check('_xlfn.VAR.P(Inputs!Z1:Z3)', '#DIV/0!');
});
test('VAR.S saves variance with the sample divisor', () => {
  check('_xlfn.VAR.S(Inputs!Q1:Q5)', 3.5, 1e-14, { ref: 'Q3', value: 8, after: 13.5 });
});
test('VAR.S counts two direct logical values', () => {
  check('_xlfn.VAR.S(TRUE,FALSE,2)', 1, 1e-14);
});
test('VAR.S ignores text and logical values inside the reference', () => {
  check('_xlfn.VAR.S(Inputs!I1:I3,1,3)', 2, 1e-14);
});
test('VAR.S refuses an error inside the reference', () => {
  refuse('_xlfn.VAR.S(Inputs!I1:I5,1,3)', 'VAR.S');
});

// ECMA-376 Part 1, 18.17.7.339.
test('VARA saves the sample variance of a centered series', () => {
  check('VARA(Inputs!Q1:Q5)', 3.5, 1e-14, { ref: 'Q3', value: 8, after: 13.5 });
});
test('VARA counts two direct logical values', () => {
  check('VARA(TRUE,FALSE,2)', 1, 1e-14);
});
test('VARA counts logical values in the reference and skips a missing cell', () => {
  check('VARA(Inputs!I2:I3,Inputs!Z1)', 0.5, 1e-14);
});
test('VARA refuses text in the reference', () => {
  refuse('VARA(Inputs!I1:I3)', 'VARA');
});
test('VARA returns zero for repeated values', () => {
  check('VARA(Inputs!C1:C2)', 0, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.341.
test('VARPA saves the population variance of a centered series', () => {
  check('VARPA(Inputs!Q1:Q5)', 2.8, 1e-14, { ref: 'Q3', value: 8, after: 10.8 });
});
test('VARPA counts two direct logical values', () => {
  check('VARPA(TRUE,FALSE,2)', 2 / 3, 1e-14);
});
test('VARPA counts logical values in the reference and skips a missing cell', () => {
  check('VARPA(Inputs!I2:I3,Inputs!Z1)', 0.25, 1e-14);
});
test('VARPA refuses text in the reference', () => {
  refuse('VARPA(Inputs!I1:I3)', 'VARPA');
});
test('VARPA rejects a range with no observations', () => {
  check('VARPA(Inputs!Z1:Z3)', '#DIV/0!');
});
