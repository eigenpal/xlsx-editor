/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './numerical-inputs';
import { records, values } from './writer-samples';

// ECMA-376 Part 1, 18.17.7.19.
test('The AVERAGEA function gives the expected result before and after the quantity edit', () => {
  check(
    'AVERAGEA(Inputs!B2:B4)',
    11 / 3,
    0,
    { ref: 'B2', value: 4, after: 13 / 3 },
    false,
    records
  );
});

// ECMA-376 Part 1, 18.17.7.54.
test('The COUNTBLANK function gives the expected result before and after the quantity edit', () => {
  check('COUNTBLANK(Inputs!B2:B5)', 1, 0, { ref: 'B2', value: 4, after: 1 }, false, records);
});

// ECMA-376 Part 1, 18.17.7.206.
test('The MAXA function gives the expected result before and after the quantity edit', () => {
  check('MAXA(Inputs!B2:B4)', 6, 0, { ref: 'B2', value: 4, after: 6 }, false, records);
});

// ECMA-376 Part 1, 18.17.7.213.
test('The MINA function gives the expected result before and after the quantity edit', () => {
  check('MINA(Inputs!B2:B4)', 2, 0, { ref: 'B2', value: 4, after: 3 }, false, records);
});

// ECMA-376 Part 1, 18.17.7.19.
test('The AVERAGEA function includes logical values and counts text in cells as zero', () => {
  check('AVERAGEA(Inputs!A2,TRUE,5)', 2, 0, undefined, false, records);
});

// ECMA-376 Part 1, 18.17.7.54.
test('The COUNTBLANK function counts the absent cells at the end of a range', () => {
  check('COUNTBLANK(Inputs!B2:B7)', 3, 0, undefined, false, records);
});

// ECMA-376 Part 1, 18.17.7.206.
test('The MAXA function includes a logical value among negative numbers', () => {
  check('MAXA(-3,TRUE)', 1, 0, undefined, false, records);
});

// ECMA-376 Part 1, 18.17.7.213.
test('The MINA function ignores a cell with nonnumeric text', () => {
  check('MINA(Inputs!A2,Inputs!B2)', 2, 0, { ref: 'B2', value: 4, after: 4 }, false, records);
});

// ECMA-376 Part 1, 18.17.7.133.
test('The GAMMALN function gives the expected result in a manual workbook', () => {
  check('GAMMALN(4)', Math.log(6), 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.189.
test('The LARGE function gives the expected result in a manual workbook', () => {
  check('LARGE(Inputs!A1:A4,2)', 3, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.209.
test('The MEDIAN function gives the expected result in a manual workbook', () => {
  check('MEDIAN(Inputs!A1:A4)', 2.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.230.
test('The NORMINV function gives the expected result in a manual workbook', () => {
  check('NORMINV(0.5,4,2)', 4, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.295.
test('The SMALL function gives the expected result in a manual workbook', () => {
  check('SMALL(Inputs!A1:A4,2)', 2, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.133.
test('The GAMMALN function reports an out-of-domain input', () => {
  check('GAMMALN(0)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.189.
test('The LARGE function reports an out-of-domain input', () => {
  check('LARGE(Inputs!A1:A4,0)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.230.
test('The NORMINV function reports an out-of-domain input', () => {
  check('NORMINV(1.1,4,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.295.
test('The SMALL function reports an out-of-domain input', () => {
  check('SMALL(Inputs!A1:A4,5)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.209.
test('The MEDIAN function uses a small independent distribution', () => {
  check('MEDIAN(1,1,2)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.209.
test('The MEDIAN function updates after the second input changes', () => {
  check('MEDIAN(Inputs!A1:A4)', 2.5, 0, { ref: 'A2', value: 8, after: 3.5 }, false, values);
});

// ECMA-376 Part 1, 18.17.7.295.
test('The SMALL function updates after the second input changes', () => {
  check('SMALL(Inputs!A1:A4,2)', 2, 0, { ref: 'A2', value: 8, after: 3 }, false, values);
});

// ECMA-376 Part 1, 18.17.7.189.
test('The LARGE function updates after the second input changes', () => {
  check('LARGE(Inputs!A1:A4,2)', 3, 0, { ref: 'A2', value: 8, after: 4 }, false, values);
});

// ECMA-376 Part 1, 18.17.7.27.
test('The BETADIST function gives the expected result in a manual workbook', () => {
  check('BETADIST(0.5,2,2)', 0.5, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.28.
test('The BETAINV function gives the expected result in a manual workbook', () => {
  check('BETAINV(0.5,2,2)', 0.5, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.32.
test('The BINOMDIST function gives the expected result in a manual workbook', () => {
  check('BINOMDIST(1,2,0.5,FALSE)', 0.5, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.36.
test('The CHIDIST function gives the expected result in a manual workbook', () => {
  check('CHIDIST(2,2)', 1 / Math.E, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.37.
test('The CHIINV function gives the expected result in a manual workbook', () => {
  check('CHIINV(0.5,2)', 2 * Math.LN2, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.38.
test('The CHITEST function gives the expected result in a manual workbook', () => {
  check('CHITEST(Inputs!A1:A4,Inputs!A1:A4)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.47.
test('The CONFIDENCE function gives the expected result in a manual workbook', () => {
  check('CONFIDENCE(0.05,1,4)', 0.979981992270027, 1e-12, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.64.
test('The CRITBINOM function gives the expected result in a manual workbook', () => {
  check('CRITBINOM(2,0.5,0.5)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.114.
test('The EXPONDIST function gives the expected result in a manual workbook', () => {
  check('EXPONDIST(0,1,TRUE)', 0, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.118.
test('The FDIST function gives the expected result in a manual workbook', () => {
  check('FDIST(1,2,2)', 0.5, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.121.
test('The FINV function gives the expected result in a manual workbook', () => {
  check('FINV(0.5,2,2)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.128.
test('The FTEST function gives the expected result in a manual workbook', () => {
  check('FTEST(Inputs!A1:A4,Inputs!C1:C4)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.131.
test('The GAMMADIST function gives the expected result in a manual workbook', () => {
  check('GAMMADIST(1,1,1,TRUE)', 1 - 1 / Math.E, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.132.
test('The GAMMAINV function gives the expected result in a manual workbook', () => {
  check('GAMMAINV(0.5,1,1)', Math.LN2, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.146.
test('The HYPGEOMDIST function gives the expected result in a manual workbook', () => {
  check('HYPGEOMDIST(1,2,2,4)', 2 / 3, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.200.
test('The LOGINV function gives the expected result in a manual workbook', () => {
  check('LOGINV(0.5,0,1)', 1, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.201.
test('The LOGNORMDIST function gives the expected result in a manual workbook', () => {
  check('LOGNORMDIST(1,0,1)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.219.
test('The MODE function gives the expected result in a manual workbook', () => {
  check('MODE(1,2,2)', 2, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.225.
test('The NEGBINOMDIST function gives the expected result in a manual workbook', () => {
  check('NEGBINOMDIST(1,2,0.5)', 0.25, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.229.
test('The NORMDIST function gives the expected result in a manual workbook', () => {
  check('NORMDIST(0,0,1,TRUE)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.231.
test('The NORMSDIST function gives the expected result in a manual workbook', () => {
  check('NORMSDIST(0)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.232.
test('The NORMSINV function gives the expected result in a manual workbook', () => {
  check('NORMSINV(0.5)', 0, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.248.
test('The PERCENTILE function gives the expected result in a manual workbook', () => {
  check('PERCENTILE(Inputs!A1:A4,0.5)', 2.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.249.
test('The PERCENTRANK function gives the expected result in a manual workbook', () => {
  check('PERCENTRANK(Inputs!A1:A3,2)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.254.
test('The POISSON function gives the expected result in a manual workbook', () => {
  check('POISSON(1,1,FALSE)', 1 / Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.264.
test('The QUARTILE function gives the expected result in a manual workbook', () => {
  check('QUARTILE(Inputs!A1:A4,2)', 2.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.269.
test('The RANK function gives the expected result in a manual workbook', () => {
  check('RANK(3,Inputs!A1:A4)', 2, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.321.
test('The TDIST function gives the expected result in a manual workbook', () => {
  check('TDIST(1,1,2)', 0.5, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.325.
test('The TINV function gives the expected result in a manual workbook', () => {
  check('TINV(0.5,1)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function gives the expected result in a manual workbook', () => {
  check('TTEST(Inputs!A1:A4,Inputs!C1:C4,2,2)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.346.
test('The WEIBULL function gives the expected result in a manual workbook', () => {
  check('WEIBULL(1,1,1,TRUE)', 1 - 1 / Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.356.
test('The ZTEST function gives the expected result in a manual workbook', () => {
  check('ZTEST(Inputs!A1:A4,2.5)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.27.
test('The BETADIST function rejects an invalid domain or parameter', () => {
  check('BETADIST(0.5,-1,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.28.
test('The BETAINV function rejects an invalid domain or parameter', () => {
  check('BETAINV(2,2,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.32.
test('The BINOMDIST function rejects an invalid domain or parameter', () => {
  check('BINOMDIST(3,2,0.5,FALSE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.36.
test('The CHIDIST function rejects an invalid domain or parameter', () => {
  check('CHIDIST(-1,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.37.
test('The CHIINV function rejects an invalid domain or parameter', () => {
  check('CHIINV(2,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.38.
test('The CHITEST function rejects an invalid domain or parameter', () => {
  check('CHITEST(Inputs!A1:A4,Inputs!B1:B3)', '#N/A', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.47.
test('The CONFIDENCE function rejects an invalid domain or parameter', () => {
  check('CONFIDENCE(0.05,0,4)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.64.
test('The CRITBINOM function rejects an invalid domain or parameter', () => {
  check('CRITBINOM(2,0.5,-1)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.114.
test('The EXPONDIST function rejects an invalid domain or parameter', () => {
  check('EXPONDIST(1,0,TRUE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.118.
test('The FDIST function rejects an invalid domain or parameter', () => {
  check('FDIST(-1,2,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.121.
test('The FINV function rejects an invalid domain or parameter', () => {
  check('FINV(2,2,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.131.
test('The GAMMADIST function rejects an invalid domain or parameter', () => {
  check('GAMMADIST(1,0,1,TRUE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.132.
test('The GAMMAINV function rejects an invalid domain or parameter', () => {
  check('GAMMAINV(2,1,1)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.146.
test('The HYPGEOMDIST function rejects an invalid domain or parameter', () => {
  check('HYPGEOMDIST(3,2,2,4)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.200.
test('The LOGINV function rejects an invalid domain or parameter', () => {
  check('LOGINV(2,0,1)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.201.
test('The LOGNORMDIST function rejects an invalid domain or parameter', () => {
  check('LOGNORMDIST(0,0,1)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.219.
test('The MODE function rejects an invalid domain or parameter', () => {
  check('MODE(Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.225.
test('The NEGBINOMDIST function rejects an invalid domain or parameter', () => {
  check('NEGBINOMDIST(1,2,-0.5)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.229.
test('The NORMDIST function rejects an invalid domain or parameter', () => {
  check('NORMDIST(0,0,0,TRUE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.232.
test('The NORMSINV function rejects an invalid domain or parameter', () => {
  check('NORMSINV(2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.248.
test('The PERCENTILE function rejects an invalid domain or parameter', () => {
  check('PERCENTILE(Inputs!A1:A4,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.249.
test('The PERCENTRANK function rejects an invalid domain or parameter', () => {
  check('PERCENTRANK(Inputs!A1:A4,2,0)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.254.
test('The POISSON function rejects an invalid domain or parameter', () => {
  check('POISSON(-1,1,FALSE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.264.
test('The QUARTILE function rejects an invalid domain or parameter', () => {
  check('QUARTILE(Inputs!A1:A4,5)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.269.
test('The RANK function rejects an invalid domain or parameter', () => {
  check('RANK(5,Inputs!A1:A4)', '#N/A', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.321.
test('The TDIST function rejects an invalid domain or parameter', () => {
  check('TDIST(1,1,3)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.325.
test('The TINV function rejects an invalid domain or parameter', () => {
  check('TINV(0.5,0)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function rejects an invalid domain or parameter', () => {
  check('TTEST(Inputs!A1:A4,Inputs!C1:C4,3,2)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.346.
test('The WEIBULL function rejects an invalid domain or parameter', () => {
  check('WEIBULL(1,-1,1,TRUE)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.356.
test('The ZTEST function rejects an invalid domain or parameter', () => {
  check('ZTEST(Inputs!A1:A4,2.5,0)', '#NUM!', 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.27.
test('The BETADIST function computes the endpoint or closed form', () => {
  check('BETADIST(0.25,1,1)', 0.25, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.28.
test('The BETAINV function computes the endpoint or closed form', () => {
  check('BETAINV(0.25,1,1)', 0.25, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.32.
test('The BINOMDIST function computes the endpoint or closed form', () => {
  check('BINOMDIST(1,2,0.5,TRUE)', 0.75, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.36.
test('The CHIDIST function computes the endpoint or closed form', () => {
  check('CHIDIST(0,2)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.37.
test('The CHIINV function computes the endpoint or closed form', () => {
  check('CHIINV(0.25,2)', 4 * Math.LN2, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.47.
test('The CONFIDENCE function computes the endpoint or closed form', () => {
  check('CONFIDENCE(0.05,2,16)', 0.979981992270027, 1e-12, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.64.
test('The CRITBINOM function computes the endpoint or closed form', () => {
  check('CRITBINOM(4,0.5,0.5)', 2, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.114.
test('The EXPONDIST function computes the endpoint or closed form', () => {
  check('EXPONDIST(0,3,FALSE)', 3, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.118.
test('The FDIST function computes the endpoint or closed form', () => {
  check('FDIST(3,2,2)', 0.25, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.121.
test('The FINV function computes the endpoint or closed form', () => {
  check('FINV(0.25,2,2)', 3, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.131.
test('The GAMMADIST function computes the endpoint or closed form', () => {
  check('GAMMADIST(1,1,1,FALSE)', 1 / Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.132.
test('The GAMMAINV function computes the endpoint or closed form', () => {
  check('GAMMAINV(0.75,1,1)', 2 * Math.LN2, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.146.
test('The HYPGEOMDIST function computes the endpoint or closed form', () => {
  check('HYPGEOMDIST(2,2,2,4)', 1 / 6, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.200.
test('The LOGINV function computes the endpoint or closed form', () => {
  check('LOGINV(0.5,1,1)', Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.201.
test('The LOGNORMDIST function computes the endpoint or closed form', () => {
  check('LOGNORMDIST(1,0,2)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.225.
test('The NEGBINOMDIST function computes the endpoint or closed form', () => {
  check('NEGBINOMDIST(0,2,0.75)', 0.5625, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.229.
test('The NORMDIST function computes the endpoint or closed form', () => {
  check('NORMDIST(0,0,1,FALSE)', 1 / Math.sqrt(2 * Math.PI), 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.231.
test('The NORMSDIST function computes the endpoint or closed form', () => {
  check('NORMSDIST(1)', 0.8413447460685429, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.232.
test('The NORMSINV function computes the endpoint or closed form', () => {
  check('NORMSINV(0.8413447460685429)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.248.
test('The PERCENTILE function computes the endpoint or closed form', () => {
  check('PERCENTILE(Inputs!A1:A4,0)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.249.
test('The PERCENTRANK function computes the endpoint or closed form', () => {
  check('PERCENTRANK(Inputs!A1:A4,4)', 1, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.254.
test('The POISSON function computes the endpoint or closed form', () => {
  check('POISSON(0,1,TRUE)', 1 / Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.264.
test('The QUARTILE function computes the endpoint or closed form', () => {
  check('QUARTILE(Inputs!A1:A4,4)', 4, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.269.
test('The RANK function computes the endpoint or closed form', () => {
  check('RANK(3,Inputs!A1:A4,1)', 3, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.321.
test('The TDIST function computes the endpoint or closed form', () => {
  check('TDIST(1,1,1)', 0.25, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.325.
test('The TINV function computes the endpoint or closed form', () => {
  check('TINV(0.5,2)', Math.sqrt(2 / 3), 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.346.
test('The WEIBULL function computes the endpoint or closed form', () => {
  check('WEIBULL(1,1,1,FALSE)', 1 / Math.E, 1e-14, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.356.
test('The ZTEST function computes the endpoint or closed form', () => {
  check('ZTEST(Inputs!A1:A4,2.5,1)', 0.5, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.38.
test('The CHITEST function uses all values in the selected samples', () => {
  check('CHITEST({2;2},{1;3})', 0.24821307898992362, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.128.
test('The FTEST function uses all values in the selected samples', () => {
  check('FTEST(Inputs!B1:B4,{4;8;6;2})', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.219.
test('The MODE function uses all values in the selected samples', () => {
  check('MODE({1;3;3;2})', 3, 0, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.333.
test('The TTEST function uses all values in the selected samples', () => {
  check('TTEST(Inputs!B1:B4,{4;8;6;2},2,1)', 1, 1e-13, undefined, false, values);
});

// ECMA-376 Part 1, 18.17.7.248.
test('The PERCENTILE function updates after the second sample changes', () => {
  check('PERCENTILE(Inputs!A1:A4,0.5)', 2.5, 0, { ref: 'A2', value: 8, after: 3.5 }, false, values);
});

// ECMA-376 Part 1, 18.17.7.264.
test('The QUARTILE function updates after the second sample changes', () => {
  check('QUARTILE(Inputs!A1:A4,2)', 2.5, 0, { ref: 'A2', value: 8, after: 3.5 }, false, values);
});
