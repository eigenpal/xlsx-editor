/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.2.
test('ACCRINT uses the default par before the required frequency', () => {
  check('ACCRINT(Inputs!L1,Inputs!L3,Inputs!L2,0.125,,1,0)', 62.5, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.3.
test('ACCRINTM uses the default par when both optional positions are absent', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125)', 62.5, 1e-13);
});
test('ACCRINTM keeps a basis after the empty par value', () => {
  check('ACCRINTM(Inputs!L1,Inputs!L2,0.125,,2)', (125 * 181) / 360, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.7.
test('AMORDEGRC multiplies the first half year by the life coefficient', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0)', 200);
});
test('AMORDEGRC charges the remaining balance after one whole year', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L3,0,Inputs!A1,0.125,0)', 275, 0, {
    ref: 'A1',
    value: 0,
    after: 400,
  });
});
test('AMORDEGRC uses the default day count with an empty basis', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.125,)', 200);
});
test('AMORDEGRC uses the default day count without a basis', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.125)', 200);
});
test('AMORDEGRC uses calendar offsets for a 1904 workbook', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0)', 200, 0, undefined, true);
});
test('AMORDEGRC truncates the basis before depreciation', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0.75)', 200);
});
test('AMORDEGRC rejects a life shorter than one year', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,1.25,0)', '#NUM!');
});
test('AMORDEGRC stops after the eighth year', () => {
  check('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,9,0.125,0)', 0);
});
test('AMORDEGRC refuses the ambiguous coefficient at four years', () => {
  refuse('AMORDEGRC(1280,Inputs!L1,Inputs!L2,0,0,0.25,0)', 'AMORDEGRC');
});
test('AMORDEGRC refuses rounding halfway between units', () => {
  refuse('AMORDEGRC(80,Inputs!L1,Inputs!L2,0,0,0.125,0)', 'AMORDEGRC');
});

// ECMA-376 Part 1, 18.17.7.8.
test('AMORLINC prorates the first charge for half a year', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0)', 80);
});
test('AMORLINC changes the first charge to a full year after a date edit', () => {
  check('AMORLINC(Inputs!N5,Inputs!L1,Inputs!L2,0,0,0.125,0)', 62.5, 0, {
    ref: 'L2',
    value: 37259,
    after: 125,
  });
});
test('AMORLINC uses a 360 day basis without the argument', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,0,0.125)', 80);
});
test('AMORLINC uses a 360 day basis for an empty argument', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,0,0.125,)', 80);
});
test('AMORLINC reads the purchase date in the 1904 system', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0)', 80, 0, undefined, true);
});
test('AMORLINC charges a full period after purchase', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,1,0.125,0)', 160);
});
test('AMORLINC truncates the basis before proration', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,0,0,0.125,0.99)', 80);
});
test('AMORLINC rejects a negative salvage value', () => {
  check('AMORLINC(1280,Inputs!L1,Inputs!L2,-1,0,0.125,0)', '#NUM!');
});
test('AMORLINC refuses a crossing of salvage during the first period', () => {
  refuse('AMORLINC(1280,Inputs!L1,Inputs!L2,1240,0,0.125,0)', 'AMORLINC');
});

// ECMA-376 Part 1, 18.17.7.318.
test('TBILLEQ saves a bond equivalent yield for a short bill', () => {
  check('TBILLEQ(Inputs!L1,Inputs!L1+90,Inputs!M1)', 365 / 2790, 1e-15, {
    ref: 'M1',
    value: 0.25,
    after: 365 / 1350,
  });
});
test('TBILLEQ rejects a bill with maturity after one year', () => {
  check('TBILLEQ(Inputs!L1,Inputs!L5,0.125)', '#NUM!');
});
test('TBILLEQ leaves longer bill pricing unresolved', () => {
  refuse('TBILLEQ(Inputs!L1,Inputs!L3,0.125)', 'TBILLEQ');
});
test('TBILLEQ uses a 30 day period after the stated settlement date', () => {
  check('TBILLEQ(Inputs!L3,Inputs!L3+30,Inputs!M2)', 365 / 1410, 1e-15, {
    ref: 'M2',
    value: 0.5,
    after: 365 / 690,
  });
});
test('TBILLEQ drops time from each supplied date', () => {
  check('TBILLEQ(36894.75,36984.125,0.125)', 365 / 2790, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.319.
test('TBILLPRICE saves the price after a 90 day discount', () => {
  check('TBILLPRICE(Inputs!L1,Inputs!L1+90,Inputs!M1)', 96.875, 0, {
    ref: 'M1',
    value: 0.25,
    after: 93.75,
  });
});
test('TBILLPRICE reads two dates 181 days apart', () => {
  check('TBILLPRICE(Inputs!L1,Inputs!L2,0.125)', 100 * (1 - 181 / 2880), 1e-13);
});
test('TBILLPRICE uses whole days between two date times', () => {
  check('TBILLPRICE(36894.875,36984.125,0.125)', 96.875);
});

// ECMA-376 Part 1, 18.17.7.320.
test('TBILLYIELD saves the yield of a 90 day bill', () => {
  check('TBILLYIELD(Inputs!L1,Inputs!L1+90,Inputs!N1-4)', 1 / 6, 1e-15, {
    ref: 'N1',
    value: 84,
    after: 1,
  });
});
test('TBILLYIELD uses actual days between two dates', () => {
  check('TBILLYIELD(Inputs!L1,Inputs!L2,80)', 90 / 181, 1e-15);
});
test('TBILLYIELD uses the whole number of days in the denominator', () => {
  check('TBILLYIELD(36894.25,36984.875,96)', 1 / 6, 1e-15);
});
