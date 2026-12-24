/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ACCRINT(0,37259,37075,0.1,1000,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ACCRINT(36894,0,37075,0.1,1000,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.2.
test('The ACCRINT function rejects serial zero at position 3 in the 1900 date system', () => {
  check('ACCRINT(36894,37259,0,0.1,1000,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ACCRINTM(0,37075,0.1,1000,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ACCRINTM(36894,0,0.1,1000,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPDAYBS(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPDAYBS(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPDAYS(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPDAYS(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPDAYSNC(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPDAYSNC(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPNCD(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPNCD(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPNUM(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPNUM(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('COUPPCD(0,37259,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('COUPPCD(37075,0,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function rejects serial zero at position 1 in the 1900 date system', () => {
  check('DISC(0,37259,90,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('DISC(36894,0,90,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function rejects serial zero at position 1 in the 1900 date system', () => {
  check('DURATION(0,37259,0.1,0.1,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function rejects serial zero at position 2 in the 1900 date system', () => {
  check('DURATION(36894,0,0.1,0.1,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.171.
test('The INTRATE function rejects serial zero at position 1 in the 1900 date system', () => {
  check('INTRATE(0,37259,100,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.171.
test('The INTRATE function rejects serial zero at position 2 in the 1900 date system', () => {
  check('INTRATE(36894,0,100,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function rejects serial zero at position 1 in the 1900 date system', () => {
  check('MDURATION(0,37259,0.1,0.1,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function rejects serial zero at position 2 in the 1900 date system', () => {
  check('MDURATION(36894,0,0.1,0.1,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ODDFPRICE(0,37259,36619,36894,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ODDFPRICE(36710,0,36619,36894,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function rejects serial zero at position 3 in the 1900 date system', () => {
  check('ODDFPRICE(36710,37259,0,36894,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function rejects serial zero at position 4 in the 1900 date system', () => {
  check('ODDFPRICE(36710,37259,36619,0,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ODDFYIELD(0,37259,36619,36894,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ODDFYIELD(36710,0,36619,36894,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function rejects serial zero at position 3 in the 1900 date system', () => {
  check('ODDFYIELD(36710,37259,0,36894,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function rejects serial zero at position 4 in the 1900 date system', () => {
  check('ODDFYIELD(36710,37259,36619,0,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ODDLPRICE(0,37075,36894,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ODDLPRICE(36984,0,36894,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.243.
test('The ODDLPRICE function rejects serial zero at position 3 in the 1900 date system', () => {
  check('ODDLPRICE(36984,37075,0,0,0,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('ODDLYIELD(0,37075,36894,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('ODDLYIELD(36984,0,36894,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.244.
test('The ODDLYIELD function rejects serial zero at position 3 in the 1900 date system', () => {
  check('ODDLYIELD(36984,37075,0,0,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function rejects serial zero at position 1 in the 1900 date system', () => {
  check('PRICE(0,37259,0.1,0.1,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function rejects serial zero at position 2 in the 1900 date system', () => {
  check('PRICE(36894,0,0.1,0.1,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.258.
test('The PRICEDISC function rejects serial zero at position 1 in the 1900 date system', () => {
  check('PRICEDISC(0,37259,0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.258.
test('The PRICEDISC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('PRICEDISC(36894,0,0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function rejects serial zero at position 1 in the 1900 date system', () => {
  check('PRICEMAT(0,37259,36710,0.1,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function rejects serial zero at position 2 in the 1900 date system', () => {
  check('PRICEMAT(36894,0,36710,0.1,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.259.
test('The PRICEMAT function rejects serial zero at position 3 in the 1900 date system', () => {
  check('PRICEMAT(36894,37259,0,0.1,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.271.
test('The RECEIVED function rejects serial zero at position 1 in the 1900 date system', () => {
  check('RECEIVED(0,37259,90,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.271.
test('The RECEIVED function rejects serial zero at position 2 in the 1900 date system', () => {
  check('RECEIVED(36894,0,90,0.1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.318.
test('The TBILLEQ function rejects serial zero at position 1 in the 1900 date system', () => {
  check('TBILLEQ(0,36984,0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.318.
test('The TBILLEQ function rejects serial zero at position 2 in the 1900 date system', () => {
  check('TBILLEQ(36894,0,0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.319.
test('The TBILLPRICE function rejects serial zero at position 1 in the 1900 date system', () => {
  check('TBILLPRICE(0,36984,0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.319.
test('The TBILLPRICE function rejects serial zero at position 2 in the 1900 date system', () => {
  check('TBILLPRICE(36894,0,0.1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.320.
test('The TBILLYIELD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('TBILLYIELD(0,36984,97.5)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.320.
test('The TBILLYIELD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('TBILLYIELD(36894,0,97.5)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function rejects serial zero at position 1 in the 1900 date system', () => {
  check('YIELD(0,37259,0.1,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function rejects serial zero at position 2 in the 1900 date system', () => {
  check('YIELD(36894,0,0.1,100,100,1,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.354.
test('The YIELDDISC function rejects serial zero at position 1 in the 1900 date system', () => {
  check('YIELDDISC(0,37259,100,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.354.
test('The YIELDDISC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('YIELDDISC(36894,0,100,110,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function rejects serial zero at position 1 in the 1900 date system', () => {
  check('YIELDMAT(0,37259,36710,0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function rejects serial zero at position 2 in the 1900 date system', () => {
  check('YIELDMAT(36894,0,36710,0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.355.
test('The YIELDMAT function rejects serial zero at position 3 in the 1900 date system', () => {
  check('YIELDMAT(36894,37259,0,0.1,100,0)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function accepts serial zero in the 1904 date system', () => {
  check('ACCRINTM(0,360,0.1,1000,2)', 100, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.91.
test('The DISC function accepts serial zero in the 1904 date system', () => {
  check('DISC(0,360,100,100,2)', 0, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function accepts serial zero in the 1904 date system', () => {
  check('COUPDAYBS(0,366,1,0)', 0, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.7.
test('The AMORDEGRC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('AMORDEGRC(2400,0,180,0,1,0.15,2)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.7.
test('The AMORDEGRC function rejects serial zero at position 3 in the 1900 date system', () => {
  check('AMORDEGRC(2400,1,0,0,1,0.15,2)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.7.
test('The AMORDEGRC function accepts serial zero in the 1904 date system', () => {
  check('AMORDEGRC(2400,0,180,0,1,0.15,2)', 731, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.8.
test('The AMORLINC function rejects serial zero at position 2 in the 1900 date system', () => {
  check('AMORLINC(2400,0,180,0,1,0.15,2)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.8.
test('The AMORLINC function rejects serial zero at position 3 in the 1900 date system', () => {
  check('AMORLINC(2400,1,0,0,1,0.15,2)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.8.
test('The AMORLINC function accepts serial zero in the 1904 date system', () => {
  check('AMORLINC(2400,0,180,0,1,0.15,2)', 360, 1e-12, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPNUM(1,367,1,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.60.
test('The COUPNCD function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPNCD(1,367,1,0)', 367);
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPPCD(1,367,1,0)', 1);
});

// ECMA-376 Part 1, 18.17.7.57.
test('The COUPDAYBS function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPDAYBS(1,367,1,0)', 0);
});

// ECMA-376 Part 1, 18.17.7.59.
test('The COUPDAYSNC function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPDAYSNC(1,367,1,0)', 360);
});

// ECMA-376 Part 1, 18.17.7.58.
test('The COUPDAYS function starts the coupon on the first day of the 1900 date system', () => {
  check('COUPDAYS(1,367,1,0)', 360);
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function rejects a change to serial zero in the 1900 date system', () => {
  check('ACCRINTM(Inputs!L1,37254,0.1,1000,2)', 100, 1e-13, {
    ref: 'L1',
    value: 0,
    after: '#NUM!',
  });
});

// ECMA-376 Part 1, 18.17.7.61.
test('The COUPNUM function refuses an ambiguous date near the start of the 1900 date system', () => {
  refuse('COUPNUM(60,367,1,0)', 'COUPNUM');
});

// ECMA-376 Part 1, 18.17.7.62.
test('The COUPPCD function refuses an ambiguous date near the start of the 1900 date system', () => {
  refuse('COUPPCD(63,425,1,0)', 'COUPPCD');
});

// ECMA-376 Part 1, 18.17.7.8.
test('The AMORLINC function refuses an ambiguous date near the start of the 1900 date system', () => {
  refuse('AMORLINC(2400,60,180,0,1,0.15,2)', 'AMORLINC');
});

// ECMA-376 Part 1, 18.17.7.3.
test('The ACCRINTM function refuses an ambiguous date near the start of the 1900 date system', () => {
  refuse('ACCRINTM(2,367,0.1,100,0)', 'ACCRINTM');
});
