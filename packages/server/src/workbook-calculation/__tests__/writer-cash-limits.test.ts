/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.235.
test('The NPER function uses the growth ratio near zero', () => {
  check('NPER(1E-20,-1,100)', 100, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.72.
test('The CUMIPMT function retains small first period interest', () => {
  check('CUMIPMT(1E-16,1,1,1,1,0)', -1e-16, 1e-30);
});

// ECMA-376 Part 1, 18.17.7.129.
test('The FV function retains the final unit after compound growth', () => {
  check('FV(1,60,-1,1)', -1, 0);
});

// ECMA-376 Part 1, 18.17.7.253.
test('The PMT function avoids overflow in the payment factor', () => {
  check('PMT(1,1050,1)', -1, 2e-15);
});

// ECMA-376 Part 1, 18.17.7.263.
test('The PV function avoids overflow in the present value factor', () => {
  check('PV(1,1050,-1)', 1, 2e-15);
});

// ECMA-376 Part 1, 18.17.7.173.
test('The IRR function removes an initial zero block before checking convergence', () => {
  check('IRR({0,0,0,0,-1,2},1E100)', 1, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function keeps a small payment between opposite payments on one date', () => {
  check('XIRR({-2,1E16,3,-1E16},{42005,42370,42370,42370})', 0.5, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.236.
test('The NPV function groups offsetting cash flows exactly at zero rate', () => {
  check('NPV(0,1E16,1,-1E16)', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function includes the net payment after same-day cancellation', () => {
  check('XNPV(1,{1E16,1,-1E16},{42005,42005,42005})', 1, 0);
});

// ECMA-376 Part 1, 18.17.7.173.
test('The IRR function recalculates after a cell edit and removes an initial zero block before checking convergence', () => {
  check('IRR({0,0,0,0,-1,2},Inputs!A1)', 1, 1e-12, { ref: 'A1', value: 1e100, after: 1 });
});

// ECMA-376 Part 1, 18.17.7.235.
test('The NPER function recalculates after a cell edit and uses the growth ratio near zero', () => {
  check('NPER(Inputs!G1,-1,100)', 100, 1e-12, { ref: 'G1', value: 1e-20, after: 100 });
});

// ECMA-376 Part 1, 18.17.7.236.
test('The NPV function recalculates after a cell edit and groups offsetting cash flows exactly at zero rate', () => {
  check('NPV(0,Inputs!A1,1,-Inputs!A1)', 1, 0, { ref: 'A1', value: 10000000000000000, after: 1 });
});

// ECMA-376 Part 1, 18.17.7.72.
test('The CUMIPMT function recalculates after a cell edit and retains small first period interest', () => {
  check('CUMIPMT(Inputs!A1,1,1,1,1,0)', -1, 1e-30, { ref: 'A1', value: 1e-16, after: -1e-16 });
});

// ECMA-376 Part 1, 18.17.7.129.
test('The FV function recalculates after a cell edit and retains the final unit after compound growth', () => {
  check('FV(1,Inputs!A1,-1,1)', -1, 0, { ref: 'A1', value: 60, after: -1 });
});

// ECMA-376 Part 1, 18.17.7.253.
test('The PMT function recalculates after a cell edit and avoids overflow in the payment factor', () => {
  check('PMT(1,Inputs!A1,1)', -2, 2e-15, { ref: 'A1', value: 1050, after: -1 });
});

// ECMA-376 Part 1, 18.17.7.263.
test('The PV function recalculates after a cell edit and avoids overflow in the present value factor', () => {
  check('PV(1,Inputs!A1,-1)', 0.5, 2e-15, { ref: 'A1', value: 1050, after: 1 });
});

// ECMA-376 Part 1, 18.17.7.263.
test('The PV function keeps the growth term after principal cancellation', () => {
  check('PV(1E-17,4,-100,400,1)', 1e-14, 1e-28);
});

// ECMA-376 Part 1, 18.17.7.263.
test('The PV function offsets the full final balance in one period', () => {
  check('PV(0.1,1,-100,100,0)', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.129.
test('The FV function retains growth on advance payments at small rates', () => {
  check('FV(1E-25,2,-0.5,1,1)', -5e-26, 1e-39);
});

// ECMA-376 Part 1, 18.17.7.256.
test('The PPMT function keeps the principal when the discount factor alone rounds to zero', () => {
  check('PPMT(2,208,1024,1E90)', -3.111464782266533e-300, 3e-312);
});

// ECMA-376 Part 1, 18.17.7.73.
test('The CUMPRINC function uses the principal before rounding a small discount', () => {
  check('CUMPRINC(0.0025,1000000,1E90,1,698331,0)', -7.512421679469913e-238, 1e-249);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function applies the compound period to very different balances', () => {
  check('RATE(600,0,-1E-300,1E300)', 9, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function retains small changes over one billion periods', () => {
  check('RATE(1E9,0,-1,2)', Math.expm1(Math.LN2 / 1e9), 2e-24);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function finds a negative rate when the initial slope is too small', () => {
  check('RATE(120,-3.76158192263132E-37,1)', -0.5, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function solves an advance schedule at a high rate', () => {
  check('RATE(2,-0.75,1,0,1)', 2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function solves the discounted equation over many periods', () => {
  check('RATE(100000,-1,100)', 0.01, 1e-15);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function keeps the scale of a small principal', () => {
  check('RATE(2,-6.25E-203,9E-203)', 0.25, 1e-14);
});

test('The RRI function uses both ends of a large contraction', () => {
  check('RRI(600,1E300,1E-300)', -0.9, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.130.
test('The FVSCHEDULE function applies a negative rate after a large intermediate balance', () => {
  check('FVSCHEDULE(1E308,{1,-0.75})', 5e307, 1e292);
});

// ECMA-376 Part 1, 18.17.7.130.
test('The FVSCHEDULE function eliminates the balance after a zero factor', () => {
  check('FVSCHEDULE(1E308,{1,-1})', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.216.
test('The MIRR function takes the root before rounding a large ratio', () => {
  check('MIRR({-1E-200,0,1E200},0,0)', 1e200, 2e187);
});

// ECMA-376 Part 1, 18.17.7.216.
test('The MIRR function keeps the scale of offsetting large cash flows', () => {
  check('MIRR({-1E308,-1E308,1E308,1E308},0,0)', 0, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.184.
test('The ISPMT function returns zero on the last payment of a large principal', () => {
  check('ISPMT(2,2,2,1E308)', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.184.
test('The ISPMT function does not round the unpaid share to the wrong amount', () => {
  check('ISPMT(1,999999999,1E9,1E9)', -1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.172.
test('The IPMT function keeps the final interest for a long schedule', () => {
  check('IPMT(1E-7,1E9,1E9,1000)', -1e-11 / (1 + 1e-7), 1e-25);
});

// ECMA-376 Part 1, 18.17.7.256.
test('The PPMT function keeps the last principal for a long schedule', () => {
  check('PPMT(1E-7,1E9,1E9,1000)', -1e-4 / (1 + 1e-7), 1e-18);
});

// ECMA-376 Part 1, 18.17.7.172.
test('The IPMT function uses the discounted second period on a two period loan', () => {
  check('IPMT(1,2,2,3)', -2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.256.
test('The PPMT function uses the full principal at zero interest', () => {
  check('PPMT(0,2,2,3,1)', -2, 0);
});

// ECMA-376 Part 1, 18.17.7.172.
test('The IPMT function has no interest portion at the first advance payment', () => {
  check('IPMT(1E-16,1,20,5,0,1)', 0, 0);
});

// ECMA-376 Part 1, 18.17.7.72.
test('The CUMIPMT function handles a billion periods without overflowing the payments', () => {
  check('CUMIPMT(0.0001,1E9,1000,1,1E9,0)', -99999000, 0);
});

// ECMA-376 Part 1, 18.17.7.73.
test('The CUMPRINC function includes all principal over a billion periods', () => {
  check('CUMPRINC(0.0001,1E9,1000,1,1E9,0)', -1000, 0);
});

// ECMA-376 Part 1, 18.17.7.72.
test('The CUMIPMT function sums small interest components without cancellation', () => {
  check('CUMIPMT(1E-16,2,1,1,2,0)', -1.5e-16, 1e-30);
});

// ECMA-376 Part 1, 18.17.7.235.
test('The NPER function handles a very large ratio of balances', () => {
  check('NPER(1,0,-1E-300,1E300)', 600 * Math.log2(10), 1e-11);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function removes a zero group before the first payment', () => {
  check('XIRR({1,-1,-1,2},{40000,40000,2900000,2900365})', 1, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function removes a zero group after the last payment', () => {
  check('XIRR({-2,1,1,-1},{40000,40365,2900365,2900365})', -0.5, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.129.
test('The FV function refuses overflow at a large growth factor', () => {
  check('FV(1,1024,0,1)', '#NUM!');
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function rejects serial zero in the 1900 date system', () => {
  check('XNPV(1,{-1,2},{0,365})', '#NUM!', 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function uses serial zero in the 1904 date system', () => {
  check('XNPV(1,{-1,2},{0,365})', 0, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function uses the first civil day in the 1900 date system', () => {
  check('XNPV(1,{-1,2},{1,367})', 0, 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function uses the upper year in the 1900 date system', () => {
  check('XNPV(1,{-1,2},{2958100,2958465})', 0, 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function rejects a serial above the upper year in the 1904 date system', () => {
  check('XNPV(1,{-1,2},{2958100,2958465})', '#NUM!', 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function uses negative dates in the 1904 date system', () => {
  check('XNPV(1,{-1,2},{-365,0})', 0, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function rejects serial zero after a date edit', () => {
  check('XNPV(1,{-1,2},Inputs!E1:E2)', 0, 1e-13, { ref: 'E1', value: 0, after: '#NUM!' });
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function accepts serial zero after a date edit in the 1904 date system', () => {
  check(
    'XNPV(1,{-1,2},Inputs!E1:E2)',
    0,
    1e-13,
    { ref: 'E1', value: 0, after: -1 + 2 * Math.pow(2, -40908 / 365) },
    true
  );
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function refuses a day without an unambiguous date', () => {
  refuse('XNPV(1,{-1,2},{60,425})', 'XNPV');
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function rejects serial zero in the 1900 date system', () => {
  check('XIRR({-1,2},{0,365})', '#NUM!', 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function uses serial zero in the 1904 date system', () => {
  check('XIRR({-1,2},{0,365})', 1, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function uses the first civil day in the 1900 date system', () => {
  check('XIRR({-1,2},{1,367})', 1, 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function uses the upper year in the 1900 date system', () => {
  check('XIRR({-1,2},{2958100,2958465})', 1, 1e-13, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function rejects a serial above the upper year in the 1904 date system', () => {
  check('XIRR({-1,2},{2958100,2958465})', '#NUM!', 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function uses negative dates in the 1904 date system', () => {
  check('XIRR({-1,2},{-365,0})', 1, 1e-13, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function rejects serial zero after a date edit', () => {
  check('XIRR({-1,2},Inputs!E1:E2)', 1, 1e-13, { ref: 'E1', value: 0, after: '#NUM!' });
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function accepts serial zero after a date edit in the 1904 date system', () => {
  check(
    'XIRR({-1,2},Inputs!E1:E2)',
    1,
    1e-13,
    { ref: 'E1', value: 0, after: Math.pow(2, 365 / 40908) - 1 },
    true
  );
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function refuses a day without an unambiguous date', () => {
  refuse('XIRR({-1,2},{60,425})', 'XIRR');
});
