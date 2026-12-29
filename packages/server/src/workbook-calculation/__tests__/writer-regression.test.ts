/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.

// ECMA-376 Part 1, 18.17.7.49.
test('CORREL correlates an orthogonal residual with a linear series', () => {
  check('CORREL(Inputs!Q1:Q5,Inputs!A1:A5)', 0, 1e-14, {
    ref: 'Q5',
    value: 7,
    after: 10 / Math.sqrt(540),
  });
});
test('CORREL correlates the scattered values with their fitted line', () => {
  check('CORREL({7;6;7;10;15},Inputs!A1:A5)', Math.sqrt(20 / 27), 1e-14);
});
test('CORREL returns the first input error', () => {
  check('CORREL(#N/A,#VALUE!)', '#N/A');
});
test('CORREL refuses sets of different sizes', () => {
  refuse('CORREL(Inputs!A1:A5,Inputs!B1:B4)', 'CORREL');
});
test('CORREL drops paired text and logical positions', () => {
  check('CORREL({1,"8",2,3},{3,TRUE,2,1})', -1, 1e-14);
});
test('COVARIANCE.P divides the centered product sum by five', () => {
  check('_xlfn.COVARIANCE.P(Inputs!B1:B5,Inputs!A1:A5)', 4, 1e-14, {
    ref: 'B5',
    value: 18,
    after: 6,
  });
});
test('COVARIANCE.P keeps the negative sign of the product sum', () => {
  check('_xlfn.COVARIANCE.P({7;6;7;10;15},{5;4;3;2;1})', -4, 1e-14);
});
test('COVARIANCE.P keeps the earlier error', () => {
  check('_xlfn.COVARIANCE.P(#N/A,#VALUE!)', '#N/A');
});
test('COVARIANCE.P excludes two nonnumeric entries in the same position', () => {
  check('_xlfn.COVARIANCE.P({1,"8",2,3},{3,TRUE,2,1})', -2 / 3, 1e-14);
});
test('COVARIANCE.S divides the centered product sum by four', () => {
  check('_xlfn.COVARIANCE.S(Inputs!B1:B5,Inputs!A1:A5)', 5, 1e-14, {
    ref: 'B5',
    value: 18,
    after: 7.5,
  });
});
test('COVARIANCE.S keeps the negative sign of the sample sum', () => {
  check('_xlfn.COVARIANCE.S({7;6;7;10;15},{5;4;3;2;1})', -5, 1e-14);
});
test('COVARIANCE.S keeps the first input error', () => {
  check('_xlfn.COVARIANCE.S(#N/A,#VALUE!)', '#N/A');
});
test('COVARIANCE.S refuses a single pair', () => {
  refuse('_xlfn.COVARIANCE.S(Inputs!B1,Inputs!A1)', 'COVARIANCE.S');
});
test('COVARIANCE.S uses only numeric pairs for the sample denominator', () => {
  check('_xlfn.COVARIANCE.S({1,"8",2,3},{3,TRUE,2,1})', -1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.126.
test('FORECAST predicts a value after the middle observation changes', () => {
  check('FORECAST(6,Inputs!B1:B5,Inputs!A1:A5)', 15, 1e-14, { ref: 'B3', value: 14, after: 16 });
});
test('FORECAST interpolates the scattered line at its center', () => {
  check('FORECAST(3,{7;6;7;10;15},Inputs!A1:A5)', 9, 1e-14);
});
test('FORECAST interprets text as the target coordinate', () => {
  check('FORECAST("6",Inputs!B1:B5,Inputs!A1:A5)', 15, 1e-14);
});
test('FORECAST reports the target error first', () => {
  check('FORECAST(Inputs!I4,#VALUE!,Inputs!A1:A5)', '#N/A');
});
test('FORECAST.LINEAR predicts the scattered line outside the observations', () => {
  check('_xlfn.FORECAST.LINEAR(Inputs!A5+1,{7;6;7;10;15},{1;2;3;4;5})', 15, 1e-14, {
    ref: 'A5',
    value: 9,
    after: 23,
  });
});
test('FORECAST.LINEAR uses a horizontal series with negative coordinates', () => {
  check('_xlfn.FORECAST.LINEAR(-2,{7,6,7,10,15},{-2,-1,0,1,2})', 5, 1e-14);
});
test('FORECAST.LINEAR accepts an integer target in text', () => {
  check('_xlfn.FORECAST.LINEAR("7",Inputs!B1:B5,Inputs!A1:A5)', 17, 1e-14);
});
test('FORECAST.LINEAR keeps the first cell error', () => {
  check('_xlfn.FORECAST.LINEAR(Inputs!I4,#VALUE!,Inputs!A1:A5)', '#N/A');
});
test('FORECAST refuses constant predictors', () => {
  refuse('FORECAST(3,{4,5,6},{2,2,2})', 'FORECAST');
});
test('FORECAST.LINEAR refuses constant predictors', () => {
  refuse('_xlfn.FORECAST.LINEAR(3,{4,5,6},{2,2,2})', 'FORECAST.LINEAR');
});

// ECMA-376 Part 1, 18.17.7.127.
test('FREQUENCY updates the upper tail after a new observation', () => {
  check('INDEX(FREQUENCY(Inputs!G1:G5,{0;2}),3,1)', 1, 0, { ref: 'G1', value: 5, after: 2 });
});
test('FREQUENCY includes the upper endpoint of a bin with repeated values', () => {
  check('INDEX(FREQUENCY(Inputs!G1:G5,{0;2}),2,1)', 2);
});
test('FREQUENCY counts all observations without numeric bins', () => {
  check('INDEX(FREQUENCY(Inputs!A1:A5,Inputs!Z1:Z2),1,1)', 5);
});
test('FREQUENCY returns a direct data error', () => {
  check('INDEX(FREQUENCY(#N/A,#VALUE!),1,1)', '#N/A');
});
test('FREQUENCY refuses unordered bins', () => {
  refuse('INDEX(FREQUENCY(Inputs!A1:A5,{3;2}),1,1)', 'FREQUENCY');
});
test('FREQUENCY excludes a text numeral from an upper bin', () => {
  check('INDEX(FREQUENCY({1;"2";3},{2}),1,1)', 1);
});

// ECMA-376 Part 1, 18.17.7.138.
test('GROWTH saves the second prediction after a change in the middle response', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5,{6;7}),2,1)', 256, 1e-11, {
    ref: 'O3',
    value: 512,
    after: 512,
  });
});
test('GROWTH uses consecutive predictors for the observed range', () => {
  check('INDEX(GROWTH(Inputs!O1:O5),5,1)', 64, 1e-12);
});
test('GROWTH keeps the predictor range empty before the target', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,,{0;1}),1,1)', 2, 1e-14);
});
test('GROWTH predicts at consecutive positions by default', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5),2,1)', 8, 1e-13);
});
test('GROWTH keeps the default target with an explicit constant flag', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5,,TRUE),3,1)', 16, 1e-13);
});
test('GROWTH fits a nonunit constant by default', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5,{0;1}),1,1)', 2, 1e-14);
});
test('GROWTH fixes the multiplier at one for zero predictors', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5,{0;1},0),1,1)', 1);
});
test('GROWTH predicts a constant for repeated positive responses', () => {
  check('INDEX(GROWTH({3,3,3},{1,2,3},{-1,4}),1,2)', 3, 1e-14);
});
test('GROWTH refuses an incomplete response range', () => {
  refuse('INDEX(GROWTH(Inputs!P1:P5),1,1)', 'GROWTH');
});
test('GROWTH uses the fitted multiplier at zero with an empty final flag', () => {
  check('INDEX(GROWTH(Inputs!O1:O5,Inputs!A1:A5,{0;1},),1,1)', 2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.170.
test('INTERCEPT recalculates the intercept after a single end point moves', () => {
  check('INTERCEPT(Inputs!B1:B5,Inputs!A1:A5)', 3, 1e-14, { ref: 'B5', value: 18, after: 1 });
});
test('INTERCEPT keeps the intercept for an orthogonal residual', () => {
  check('INTERCEPT({7;6;7;10;15},Inputs!A1:A5)', 3, 1e-14);
});
test('INTERCEPT allows a horizontal line', () => {
  check('INTERCEPT({5,5,5},{1,2,3})', 5);
});
test('INTERCEPT ignores a pair of nonnumeric positions', () => {
  check('INTERCEPT({5,TRUE,7,9},{1,"9",2,3})', 3, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.195.
test('LINEST updates the slope after a change in the last response', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5,TRUE,FALSE),1,1)', 2, 1e-14, {
    ref: 'B5',
    value: 18,
    after: 3,
  });
});
test('LINEST uses consecutive predictors for the intercept', () => {
  check('INDEX(LINEST(Inputs!B1:B5),1,2)', 3);
});
test('LINEST keeps an empty predictor position for the origin fit', () => {
  check('INDEX(LINEST(Inputs!B1:B5,,FALSE),1,1)', 155 / 55, 1e-14);
});
test('LINEST fits an intercept by default', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5),1,2)', 3);
});
test('LINEST keeps the intercept before the statistics flag', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5,,FALSE),1,2)', 3);
});
test('LINEST forces the intercept to zero without requesting statistics', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5,FALSE),1,2)', 0);
});
test('LINEST reads a numeric zero as a false constant flag', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5,0),1,1)', 155 / 55, 1e-14);
});
test('LINEST stops at the first error in the responses', () => {
  check('INDEX(LINEST(#N/A,#VALUE!),1,1)', '#N/A');
});
test('LINEST refuses a second independent variable', () => {
  refuse('INDEX(LINEST(Inputs!B1:B5,Inputs!J1:K5),1,1)', 'LINEST');
});
// The residuals are 2, -1, -2, -1 and 2. They have sum zero and squared sum 14.
test('LINEST returns the fitted slope in the statistics array', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),1,1)', 2, 1e-14);
});
test('LINEST returns the fitted intercept in the statistics array', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),1,2)', 3, 1e-14);
});
test('LINEST returns the slope standard error', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),2,1)', Math.sqrt(14 / 30), 1e-14);
});
test('LINEST returns the intercept standard error', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),2,2)', Math.sqrt(77 / 15), 1e-14);
});
test('LINEST returns the coefficient of determination', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),3,1)', 20 / 27, 1e-14);
});
test('LINEST returns the prediction standard error', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),3,2)', Math.sqrt(14 / 3), 1e-14);
});
test('LINEST returns the ratio of the two mean squares', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),4,1)', 120 / 14, 1e-14);
});
test('LINEST returns the residual degrees of freedom', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),4,2)', 3);
});
test('LINEST returns the regression sum of squares', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),5,1)', 40, 1e-14);
});
test('LINEST returns the residual sum of squares', () => {
  check('INDEX(LINEST({7;6;7;10;15},Inputs!A1:A5,TRUE,TRUE),5,2)', 14, 1e-14);
});
test('LINEST fits the smallest distinct pair of predictors', () => {
  check('INDEX(LINEST({-3,3},{-1,2}),1,1)', 2, 1e-14);
});
test('LINEST uses the two coefficient result for an empty statistics flag', () => {
  check('INDEX(LINEST(Inputs!B1:B5,Inputs!A1:A5,FALSE,),1,2)', 0);
});

// ECMA-376 Part 1, 18.17.7.199.
test('LOGEST saves the exponential multiplier', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,TRUE,FALSE),1,1)', 2, 1e-14, {
    ref: 'O5',
    value: 128,
    after: Math.pow(2, 1.2),
  });
});
test('LOGEST fits consecutive predictors when no range follows', () => {
  check('INDEX(LOGEST(Inputs!O1:O5),1,2)', 2, 1e-14);
});
test('LOGEST fits through one for an empty predictor slot', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,,FALSE),1,1)', Math.pow(2, 70 / 55), 1e-14);
});
test('LOGEST fits the constant by default', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5),1,2)', 2, 1e-14);
});
test('LOGEST uses the default constant before the final flag', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,,FALSE),1,2)', 2, 1e-14);
});
test('LOGEST returns the fixed constant without statistics', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,FALSE),1,2)', 1);
});
test('LOGEST interprets a numeric zero as a false flag', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,0),1,1)', Math.pow(2, 70 / 55), 1e-14);
});
test('LOGEST keeps the first response error', () => {
  check('INDEX(LOGEST(#N/A,#VALUE!),1,1)', '#N/A');
});
test('LOGEST refuses the statistics array', () => {
  refuse('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,TRUE,TRUE),3,1)', 'LOGEST');
});
test('LOGEST fits a multiplier from two positive observations', () => {
  check('INDEX(LOGEST({3,27},{0,2}),1,1)', 3, 1e-14);
});
test('LOGEST leaves statistics off for an empty final slot', () => {
  check('INDEX(LOGEST(Inputs!O1:O5,Inputs!A1:A5,FALSE,),1,2)', 1);
});

// ECMA-376 Part 1, 18.17.7.247.
test('PEARSON saves a negative correlation for a scattered line', () => {
  check('PEARSON({7;6;7;10;15},{5;4;3;2;1})', -Math.sqrt(20 / 27), 1e-14);
});
test('PEARSON returns zero for an orthogonal residual', () => {
  check('PEARSON(Inputs!A1:A5,Inputs!Q1:Q5)', 0, 1e-14);
});
test('PEARSON returns the first error', () => {
  check('PEARSON(#VALUE!,#N/A)', '#VALUE!');
});
test('PEARSON excludes text and logical values at the same position', () => {
  check('PEARSON({1,"8",2,3},{3,TRUE,2,1})', -1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.283.
test('RSQ saves the explained share of the total variation', () => {
  check('RSQ({7;6;7;10;15},Inputs!A1:A5)', 20 / 27, 1e-14);
});
test('RSQ returns zero for orthogonal data', () => {
  check('RSQ(Inputs!Q1:Q5,Inputs!A1:A5)', 0, 1e-14);
});
test('RSQ returns the response error first', () => {
  check('RSQ(#N/A,#VALUE!)', '#N/A');
});
test('RSQ keeps the numeric pairs and ignores a common text position', () => {
  check('RSQ({1,"8",2,3},{3,"1",2,1})', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.294.
test('SLOPE recalculates the slope after a single end point moves', () => {
  check('SLOPE(Inputs!B1:B5,Inputs!A1:A5)', 2, 1e-14, { ref: 'B5', value: 18, after: 3 });
});
test('SLOPE preserves the slope with orthogonal residuals', () => {
  check('SLOPE({7;6;7;10;15},Inputs!A1:A5)', 2, 1e-14);
});
test('SLOPE stops at the first response error', () => {
  check('SLOPE(#N/A,#VALUE!)', '#N/A');
});
test('SLOPE omits a pair of logical values before the fit', () => {
  check('SLOPE({5,FALSE,7,9},{1,TRUE,2,3})', 2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.303.
test('STEYX uses three degrees of freedom for five observations', () => {
  check('STEYX({7;6;7;10;15},Inputs!A1:A5)', Math.sqrt(14 / 3), 1e-14);
});
test('STEYX returns the prediction error after centering', () => {
  check('STEYX({1;3;1;3},{1;2;3;4})', Math.sqrt(1.6), 1e-14);
});
test('STEYX stops on the first dependent error', () => {
  check('STEYX(#VALUE!,#N/A)', '#VALUE!');
});
test('STEYX uses three remaining pairs for a perfect fit', () => {
  check('STEYX({5,FALSE,7,9},{1,"7",2,3})', 0, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.328.
test('TREND predicts the second value after a change in the last response', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!A1:A5,{6;7}),2,1)', 17, 1e-14, {
    ref: 'B5',
    value: 18,
    after: 22,
  });
});
test('TREND assumes consecutive predictors', () => {
  check('INDEX(TREND(Inputs!B1:B5),5,1)', 13);
});
test('TREND keeps the predictor empty before new coordinates', () => {
  check('INDEX(TREND(Inputs!B1:B5,,{-1;0}),1,1)', 1);
});
test('TREND reuses the observed predictors by default', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!H1:H5),2,1)', 7);
});
test('TREND keeps the predictors when the new range is empty', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!H1:H5,,TRUE),5,1)', 13);
});
test('TREND predicts a constant when the predictor is zero', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!A1:A5,{0;1}),1,1)', 3);
});
test('TREND uses a numeric flag for a line through zero', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!A1:A5,{0;1},0),1,1)', 0);
});
test('TREND returns the first response error', () => {
  check('INDEX(TREND(#N/A,#VALUE!),1,1)', '#N/A');
});
test('TREND refuses a second independent variable', () => {
  refuse('INDEX(TREND(Inputs!B1:B5,Inputs!J1:K5),1,1)', 'TREND');
});
test('TREND extrapolates from two distinct observations', () => {
  check('INDEX(TREND({-3,3},{-1,2},5),1,1)', 9, 1e-14);
});
test('TREND uses a fitted intercept for an empty final flag', () => {
  check('INDEX(TREND(Inputs!B1:B5,Inputs!A1:A5,{0;1},),1,1)', 3);
});
