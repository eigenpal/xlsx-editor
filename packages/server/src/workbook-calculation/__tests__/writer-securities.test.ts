/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function uses the stated dates and amounts', () => {
  check('ACCRINT(36894,37259,37075,0.1,1000,1,0)', 50, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function uses the stated dates and amounts', () => {
  check('ACCRINTM(36894,37075,0.1,1000,0)', 50, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function uses the stated dates and amounts', () => {
  check('COUPDAYBS(37075,37259,1,0)', 180);
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function uses the stated dates and amounts', () => {
  check('COUPDAYS(37075,37259,1,0)', 360);
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function uses the stated dates and amounts', () => {
  check('COUPDAYSNC(37075,37259,1,0)', 180);
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function uses the stated dates and amounts', () => {
  check('COUPNCD(37075,37259,1,0)', 37259);
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function uses the stated dates and amounts', () => {
  check('COUPNUM(37075,37259,1,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function uses the stated dates and amounts', () => {
  check('COUPPCD(37075,37259,1,0)', 36894);
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function uses the stated dates and amounts', () => {
  check('DISC(36894,37259,90,100,0)', 0.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function uses the stated dates and amounts', () => {
  check('DURATION(36894,37259,0.1,0.1,1,0)', 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.171.
test('The INTRATE function uses the stated dates and amounts', () => {
  check('INTRATE(36894,37259,100,110,0)', 0.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function uses the stated dates and amounts', () => {
  check('MDURATION(36894,37259,0.1,0.1,1,0)', 1 / 1.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function uses the stated dates and amounts', () => {
  check('ODDFPRICE(36710,37259,36619,36894,0,0,100,1,0)', 100, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function uses the stated dates and amounts', () => {
  check('ODDFYIELD(36710,37259,36619,36894,0,100,100,1,0)', 0, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function uses the stated dates and amounts', () => {
  check('ODDLPRICE(36984,37075,36894,0,0,100,1,0)', 100, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function uses the stated dates and amounts', () => {
  check('ODDLYIELD(36984,37075,36894,0,100,100,1,0)', 0, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function uses the stated dates and amounts', () => {
  check('PRICE(36894,37259,0.1,0.1,100,1,0)', 100, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.258.
test('The PRICEDISC function uses the stated dates and amounts', () => {
  check('PRICEDISC(36894,37259,0.1,100,0)', 90, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function uses the stated dates and amounts', () => {
  check('PRICEMAT(36894,37259,36710,0.1,0.1,0)', 115 / 1.1 - 5, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.271.
test('The RECEIVED function uses the stated dates and amounts', () => {
  check('RECEIVED(36894,37259,90,0.1,0)', 100, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.318.
test('The TBILLEQ function uses the stated dates and amounts', () => {
  check('TBILLEQ(36894,36984,0.1)', 36.5 / 351, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.319.
test('The TBILLPRICE function uses the stated dates and amounts', () => {
  check('TBILLPRICE(36894,36984,0.1)', 97.5, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.320.
test('The TBILLYIELD function uses the stated dates and amounts', () => {
  check('TBILLYIELD(36894,36984,97.5)', 10 / 97.5, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses the stated dates and amounts', () => {
  check('YIELD(36894,37259,0.1,100,100,1,0)', 0.1, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.354.
test('The YIELDDISC function uses the stated dates and amounts', () => {
  check('YIELDDISC(36894,37259,100,110,0)', 0.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function uses the stated dates and amounts', () => {
  check('YIELDMAT(36894,37259,36710,0.1,100,0)', 115 / 105 - 1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function uses dates in the 1904 system', () => {
  check('ACCRINT(35432,35797,35613,0.1,1000,1,0)', 50, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function uses dates in the 1904 system', () => {
  check('ACCRINTM(35432,35613,0.1,1000,0)', 50, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function uses dates in the 1904 system', () => {
  check('COUPDAYBS(35613,35797,1,0)', 180, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function uses dates in the 1904 system', () => {
  check('COUPDAYS(35613,35797,1,0)', 360, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function uses dates in the 1904 system', () => {
  check('COUPDAYSNC(35613,35797,1,0)', 180, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function uses dates in the 1904 system', () => {
  check('COUPNCD(35613,35797,1,0)', 35797, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function uses dates in the 1904 system', () => {
  check('COUPNUM(35613,35797,1,0)', 1, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function uses dates in the 1904 system', () => {
  check('COUPPCD(35613,35797,1,0)', 35432, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function uses dates in the 1904 system', () => {
  check('DISC(35432,35797,90,100,0)', 0.1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function uses dates in the 1904 system', () => {
  check('DURATION(35432,35797,0.1,0.1,1,0)', 1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.171.
test('The INTRATE function uses dates in the 1904 system', () => {
  check('INTRATE(35432,35797,100,110,0)', 0.1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function uses dates in the 1904 system', () => {
  check('MDURATION(35432,35797,0.1,0.1,1,0)', 1 / 1.1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function uses dates in the 1904 system', () => {
  check('ODDFPRICE(35248,35797,35157,35432,0,0,100,1,0)', 100, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function uses dates in the 1904 system', () => {
  check('ODDFYIELD(35248,35797,35157,35432,0,100,100,1,0)', 0, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function uses dates in the 1904 system', () => {
  check('ODDLPRICE(35522,35613,35432,0,0,100,1,0)', 100, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function uses dates in the 1904 system', () => {
  check('ODDLYIELD(35522,35613,35432,0,100,100,1,0)', 0, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function uses dates in the 1904 system', () => {
  check('PRICE(35432,35797,0.1,0.1,100,1,0)', 100, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.258.
test('The PRICEDISC function uses dates in the 1904 system', () => {
  check('PRICEDISC(35432,35797,0.1,100,0)', 90, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function uses dates in the 1904 system', () => {
  check('PRICEMAT(35432,35797,35248,0.1,0.1,0)', 115 / 1.1 - 5, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.271.
test('The RECEIVED function uses dates in the 1904 system', () => {
  check('RECEIVED(35432,35797,90,0.1,0)', 100, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.318.
test('The TBILLEQ function uses dates in the 1904 system', () => {
  check('TBILLEQ(35432,35522,0.1)', 36.5 / 351, 1e-15, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.319.
test('The TBILLPRICE function uses dates in the 1904 system', () => {
  check('TBILLPRICE(35432,35522,0.1)', 97.5, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.320.
test('The TBILLYIELD function uses dates in the 1904 system', () => {
  check('TBILLYIELD(35432,35522,97.5)', 10 / 97.5, 1e-15, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses dates in the 1904 system', () => {
  check('YIELD(35432,35797,0.1,100,100,1,0)', 0.1, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.354.
test('The YIELDDISC function uses dates in the 1904 system', () => {
  check('YIELDDISC(35432,35797,100,110,0)', 0.1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function uses dates in the 1904 system', () => {
  check('YIELDMAT(35432,35797,35248,0.1,100,0)', 115 / 105 - 1, 1e-14, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function returns an error for invalid terms', () => {
  check('ACCRINT(36894,37259,37075,-0.1,1000,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function returns an error for invalid terms', () => {
  check('ACCRINTM(36894,37075,-0.1,1000,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function returns an error for invalid terms', () => {
  check('COUPDAYBS(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function returns an error for invalid terms', () => {
  check('COUPDAYS(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function returns an error for invalid terms', () => {
  check('COUPDAYSNC(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function returns an error for invalid terms', () => {
  check('COUPNCD(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function returns an error for invalid terms', () => {
  check('COUPNUM(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function returns an error for invalid terms', () => {
  check('COUPPCD(37075,37259,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function returns an error for invalid terms', () => {
  check('DISC(37259,37259,90,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function returns an error for invalid terms', () => {
  check('DURATION(36894,37259,0.1,0.1,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.171.
test('The INTRATE function returns an error for invalid terms', () => {
  check('INTRATE(36894,37259,0,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function returns an error for invalid terms', () => {
  check('MDURATION(36894,37259,0.1,0.1,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function returns an error for invalid terms', () => {
  check('ODDFPRICE(36710,37259,36619,36894,0,0,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function returns an error for invalid terms', () => {
  check('ODDFYIELD(36710,37259,36619,36894,0,100,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function returns an error for invalid terms', () => {
  check('ODDLPRICE(36984,37075,36894,0,0,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function returns an error for invalid terms', () => {
  check('ODDLYIELD(36984,37075,36894,0,100,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function returns an error for invalid terms', () => {
  check('PRICE(36894,37259,0.1,0.1,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.258.
test('The PRICEDISC function returns an error for invalid terms', () => {
  check('PRICEDISC(36894,37259,-0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function returns an error for invalid terms', () => {
  check('PRICEMAT(36894,37259,36710,0.1,0.1,5)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.271.
test('The RECEIVED function returns an error for invalid terms', () => {
  check('RECEIVED(36894,37259,0,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.318.
test('The TBILLEQ function returns an error for invalid terms', () => {
  check('TBILLEQ(36894,36984,-0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.319.
test('The TBILLPRICE function returns an error for invalid terms', () => {
  check('TBILLPRICE(36894,36984,-0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.320.
test('The TBILLYIELD function returns an error for invalid terms', () => {
  check('TBILLYIELD(36894,36984,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function returns an error for invalid terms', () => {
  check('YIELD(36894,37259,0.1,100,100,3,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.354.
test('The YIELDDISC function returns an error for invalid terms', () => {
  check('YIELDDISC(36894,37259,0,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function returns an error for invalid terms', () => {
  check('YIELDMAT(36894,37259,36710,0.1,100,5)', '#NUM!');
});
