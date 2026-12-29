/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { test } from 'bun:test';
import { check, refuse } from './numerical-inputs';

// The extension calls use stored names and the mathematical identities in these cases.
// ECMA-376 Part 1, 18.17.2.4 and 18.17.2.6 describe the argument and result types.

// ECMA-376 Part 1, 18.17.7.72.
test('CUMIPMT adds the interest on two end payments', () => {
  check('CUMIPMT(Inputs!M2,2,90,1,2,0)', -35, 1e-12, { ref: 'M2', value: 0.5, after: -72 });
});
test('CUMIPMT starts with an interest free payment in advance', () => {
  check('CUMIPMT(Inputs!M2,2,90,1,2,1)', -10, 1e-12);
});
test('CUMIPMT truncates the period count before finding interest', () => {
  check('CUMIPMT(0.25,2.9,90,2,2,0)', -12.5, 1e-12);
});
test('CUMIPMT keeps the first argument error before a later error', () => {
  check('CUMIPMT(Inputs!I4,2,90,1,2,Inputs!I5)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.73.
test('CUMPRINC saves the principal in the second end payment', () => {
  check('CUMPRINC(Inputs!M2,2,90,2,2,0)', -50, 1e-12, { ref: 'M2', value: 0.5, after: -54 });
});
test('CUMPRINC pays the full principal over two advance payments', () => {
  check('CUMPRINC(Inputs!M2,2,90,1,2,1)', -90, 1e-12);
});
test('CUMPRINC truncates the timing flag before the first payment', () => {
  check('CUMPRINC(0.25,2,90,1,1,1.9)', -50, 1e-12);
});
test('CUMPRINC keeps an error in the starting period', () => {
  check('CUMPRINC(0.25,2,90,Inputs!I5,Inputs!I4,1)', '#VALUE!');
});

// ECMA-376 Part 1, 18.17.7.80.
test('DB applies a half year in the first period', () => {
  check('DB(Inputs!N1,25,2,1,6)', 25, 0, { ref: 'N1', value: 400, after: 150 });
});
test('DB applies the unexpired half year to the remaining balance', () => {
  check('DB(Inputs!N1,25,2,3,6)', 9.375);
});
test('DB uses a full year when month is absent', () => {
  check('DB(100,25,2,2)', 25);
});
test('DB requires a nonnegative salvage value', () => {
  check('DB(100,-1,2,1)', '#NUM!');
});
test('DB leaves the disputed empty month unresolved', () => {
  refuse('DB(100,25,2,1,)', 'DB');
});
test('DB converts a six month term from text', () => {
  check('DB(100,25,2,1,"6")', 25);
});

// ECMA-376 Part 1, 18.17.7.83.
test('DDB stops exactly at salvage on the last charge', () => {
  check('DDB(Inputs!N1,30,4,2)', 20, 1e-13, { ref: 'N1', value: 200, after: 50 });
});
test('DDB uses twice the straight line rate by default', () => {
  check('DDB(800,100,4,3)', 100, 1e-12);
});
test('DDB uses a supplied rate for a single period', () => {
  check('DDB(Inputs!N2,25,4,2,1)', 37.5, 1e-13);
});
test('DDB rejects negative salvage before charging a period', () => {
  check('DDB(100,-10,4,2)', '#NUM!');
});
test('DDB uses an integer period from text', () => {
  check('DDB(80,10,4,"2")', 20, 1e-13);
});
test('DDB refuses an empty factor after an explicit comma', () => {
  refuse('DDB(800,100,4,3,)', 'DDB');
});

// ECMA-376 Part 1, 18.17.7.95.
test('DOLLARDE converts a price in thirty-seconds', () => {
  check('DOLLARDE(4.08,Inputs!O4)', 4.25, 2e-15, { ref: 'O4', value: 16, after: 4.5 });
});
test('DOLLARDE uses three decimal positions for a denominator over one hundred', () => {
  check('DOLLARDE(5.064,Inputs!O5*2)', 5.5, 4e-15);
});
test('DOLLARDE propagates the price error first', () => {
  check('DOLLARDE(Inputs!I4,Inputs!I5)', '#N/A');
});
test('DOLLARDE truncates the denominator before conversion', () => {
  check('DOLLARDE(3.04,16.9)', 3.25, 2e-15);
});

// ECMA-376 Part 1, 18.17.7.96.
test('DOLLARFR converts a half unit to thirty-seconds', () => {
  check('DOLLARFR(2.5,Inputs!O4)', 2.16, 1e-15, { ref: 'O4', value: 16, after: 2.08 });
});
test('DOLLARFR uses three positions for a denominator of 128', () => {
  check('DOLLARFR(2.5,Inputs!O5*2)', 2.064, 1e-15);
});
test('DOLLARFR propagates the price error before the denominator error', () => {
  check('DOLLARFR(Inputs!I5,Inputs!I4)', '#VALUE!');
});
test('DOLLARFR truncates the denominator before conversion', () => {
  check('DOLLARFR(3.25,16.9)', 3.04, 2e-15);
});

// ECMA-376 Part 1, 18.17.7.106.
test('EFFECT compounds a nominal half twice per year', () => {
  check('EFFECT(Inputs!M3,2)', 0.5625, 1e-15, { ref: 'M3', value: 1, after: 1.25 });
});
test('EFFECT truncates the number of compounding periods', () => {
  check('EFFECT(0.5,2.9)', 0.5625, 1e-15);
});
test('EFFECT preserves a small annual rate', () => {
  check('EFFECT(Inputs!M1,1)', 0.125, 1e-16);
});
test('EFFECT reports the first argument error', () => {
  check('EFFECT(Inputs!I4,Inputs!I5)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.129.
test('FV truncates fractional periods and saves the advance value', () => {
  check('FV(Inputs!M2,2.9,-40,0,1)', 112.5, 1e-12, { ref: 'M2', value: 0.5, after: 150 });
});
test('FV assumes no starting balance for two deposits', () => {
  check('FV(0.25,2,-40)', 90, 1e-13);
});
test('FV leaves the balance empty for advance deposits', () => {
  check('FV(0.25,2,-40,,1)', 112.5, 1e-12);
});
test('FV uses payments at the end by default', () => {
  check('FV(0.25,2,-40,-64)', 190, 1e-12);
});
test('FV uses end payments for an empty timing argument', () => {
  check('FV(0.25,2,-40,-64,)', 190, 1e-12);
});
test('FV reads a numeric deposit from text', () => {
  check('FV(0.25,2,"-40",-64,0)', 190, 1e-12);
});
test('FV keeps the earlier formula error', () => {
  check('FV(Inputs!I4,Inputs!I5,-40)', '#N/A');
});
test('FV uses the term and rate from different columns', () => {
  check('FV(Inputs!M2,Inputs!A2,-40,-64)', 190, 1e-12, { ref: 'A2', value: 1, after: 120 });
});

// ECMA-376 Part 1, 18.17.7.130.
test('FVSCHEDULE treats a missing rate as no interest', () => {
  check('FVSCHEDULE(10,Inputs!P1:P3)', 200, 0, { ref: 'P2', value: 1, after: 400 });
});
test('FVSCHEDULE compounds a loss after a gain', () => {
  check('FVSCHEDULE(8,{0.25;-0.5})', 5);
});
test('FVSCHEDULE loses the principal at a minus one rate', () => {
  check('FVSCHEDULE(999,{0.5;-1;0.25})', 0);
});
test('FVSCHEDULE keeps an error in the principal', () => {
  check('FVSCHEDULE(Inputs!I4,Inputs!M1:M3)', '#N/A');
});
test('FVSCHEDULE leaves a text rate unresolved', () => {
  refuse('FVSCHEDULE(10,Inputs!I1:I2)', 'FVSCHEDULE');
});
test('FVSCHEDULE reads a principal from integer text', () => {
  check('FVSCHEDULE("8",{0.5;0.25})', 15, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.172.
test('IPMT saves the second interest payment', () => {
  check('IPMT(Inputs!M2,2,2,90,0,0)', -12.5, 1e-12, { ref: 'M2', value: 0.5, after: -27 });
});
test('IPMT assumes a zero terminal balance', () => {
  check('IPMT(0.25,1,2,90)', -22.5, 1e-12);
});
test('IPMT leaves the balance empty for the second advance payment', () => {
  check('IPMT(0.25,2,2,90,,1)', -10, 1e-12);
});
test('IPMT uses end payments with an explicit future balance', () => {
  check('IPMT(0.25,1,2,90,10)', -22.5, 1e-12);
});
test('IPMT defaults an empty timing argument to zero', () => {
  check('IPMT(0.25,1,2,90,10,)', -22.5, 1e-12);
});
test('IPMT keeps the period error before the balance error', () => {
  check('IPMT(0.25,Inputs!I4,2,Inputs!I5)', '#N/A');
});
test('IPMT uses a referenced payment period and term', () => {
  check('IPMT(Inputs!M2,Inputs!A1,Inputs!A2,90)', -22.5, 1e-12, {
    ref: 'A1',
    value: 2,
    after: -12.5,
  });
});
test('IPMT receives the payment period as text', () => {
  check('IPMT(0.25,"1",2,90)', -22.5, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.173.
test('IRR recalculates the unique positive root after the final payment changes', () => {
  check('IRR(Inputs!D1:D3,0.05)', 0.25, 2e-14, { ref: 'D3', value: 81, after: 0.125 });
});
test('IRR finds a negative root from its default guess', () => {
  check('IRR({-100;81})', -0.19, 2e-14);
});
test('IRR uses the default for an empty guess', () => {
  check('IRR({-8;0;18},)', 0.5, 2e-14);
});
test('IRR ignores nonnumeric positions in a cash sequence', () => {
  check('IRR({-64;"none";FALSE;0;100},0.125)', 0.25, 2e-14);
});
test('IRR returns the guess error after reading the sequence', () => {
  check('IRR(Inputs!D1:D3,Inputs!I4)', '#N/A');
});
test('IRR refuses the competing roots one and two', () => {
  refuse('IRR({-1;5;-6},1.5)', 'IRR');
});
test('IRR refuses a first iteration below the domain', () => {
  refuse('IRR({-100;110},3)', 'IRR');
});

// ECMA-376 Part 1, 18.17.7.184.
test('ISPMT applies a declining principal at the midpoint', () => {
  check('ISPMT(Inputs!M2,2,4,80)', -10, 0, { ref: 'M2', value: 0.5, after: -20 });
});
test('ISPMT charges no interest at the last period', () => {
  check('ISPMT(Inputs!M2,4,4,80)', 0);
});
test('ISPMT propagates the first cell error', () => {
  check('ISPMT(Inputs!I4,Inputs!I5,4,80)', '#N/A');
});
test('ISPMT reads a period number from text', () => {
  check('ISPMT(0.25,"1",4,80)', -15, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.216.
test('MIRR discounts a second investment and compounds a first return', () => {
  check('MIRR({-80;-25;20;100},Inputs!M2,0.25)', Math.cbrt(1.25) - 1, 1e-14, {
    ref: 'M2',
    value: 1,
    after: Math.cbrt(125 / 92.5) - 1,
  });
});
test('MIRR has a zero return after equal payments', () => {
  check('MIRR({-80;80},0,0)', 0);
});
test('MIRR skips logical values while counting periods', () => {
  check('MIRR({-64;TRUE;0;100},0.25,0.25)', 0.25, 2e-14);
});
test('MIRR keeps the finance rate error before reinvestment', () => {
  check('MIRR(Inputs!D1:D3,Inputs!I4,Inputs!I5)', '#N/A');
});

// ECMA-376 Part 1, 18.17.7.228.
test('NOMINAL recovers the nominal rate from two compounds', () => {
  check('NOMINAL(0.5625,Inputs!A2)', 0.5, 1e-15, { ref: 'A2', value: 1, after: 0.5625 });
});
test('NOMINAL truncates a fractional compounding count', () => {
  check('NOMINAL(1.25,2.25)', 1, 1e-15);
});
test('NOMINAL reads the annual rate from a cell', () => {
  check('NOMINAL(Inputs!M3,1)', 0.5, 1e-15);
});
test('NOMINAL stops at a cell error before conversion', () => {
  check('NOMINAL(Inputs!I5,Inputs!I4)', '#VALUE!');
});

// ECMA-376 Part 1, 18.17.7.235.
test('NPER saves the duration for two equal end payments', () => {
  check('NPER(0.25,-62.5,Inputs!N1-10)', 2, 1e-13, { ref: 'N1', value: 60, after: 1 });
});
test('NPER assumes a zero terminal balance', () => {
  check('NPER(0.25,-50,72)', 2, 1e-13);
});
test('NPER allows a blank terminal balance in an advance annuity', () => {
  check('NPER(0.25,-50,90,,1)', 2, 1e-13);
});
test('NPER uses end payments without a timing argument', () => {
  check('NPER(0.25,-62.5,90,0)', 2, 1e-13);
});
test('NPER uses end payments with an empty timing argument', () => {
  check('NPER(0.25,-62.5,90,0,)', 2, 1e-13);
});
test('NPER returns the rate error before the payment error', () => {
  check('NPER(Inputs!I4,Inputs!I5,90)', '#N/A');
});
test('NPER takes a referenced rate and balance', () => {
  check('NPER(Inputs!M2,-50,Inputs!N1-28)', 2, 1e-13, { ref: 'N1', value: 68, after: 1 });
});
test('NPER reads a negative payment from text', () => {
  check('NPER(0.25,"-50",72)', 2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.236.
test('NPV treats the first cash flow as one period ahead', () => {
  check('NPV(1,Inputs!D1:D3)', -19.5, 1e-13, { ref: 'D3', value: 128, after: -16 });
});
test('NPV skips an absent payment without advancing the period', () => {
  check('NPV(1,Inputs!P1:P3)', 2.75, 1e-13);
});
test('NPV includes logical and numeric text arguments directly', () => {
  check('NPV(1,TRUE,"2")', 1, 1e-13);
});
test('NPV returns a rate error before the value list', () => {
  check('NPV(Inputs!I4,1,2,3)', '#N/A');
});
test('PDURATION saves the periods to reach a target value', () => {
  check('_xlfn.PDURATION(Inputs!M2,64,100)', 2, 1e-13, { ref: 'M2', value: 0.5625, after: 1 });
});
test('PDURATION propagates the rate error before the principal error', () => {
  check('_xlfn.PDURATION(Inputs!I4,Inputs!I5,100)', '#N/A');
});
test('PDURATION uses two balances in separate cells', () => {
  check('_xlfn.PDURATION(Inputs!M5-1,Inputs!O2,Inputs!O5)', 3, 1e-13, {
    ref: 'O2',
    value: 16,
    after: 2,
  });
});
test('PDURATION uses an integer principal from text', () => {
  check('_xlfn.PDURATION(1,"8",64)', 3, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.253.
test('PMT saves the payment at the start of the period', () => {
  check('PMT(Inputs!M2,2,90,0,1)', -50, 1e-12, { ref: 'M2', value: 0.5, after: -54 });
});
test('PMT uses a zero future balance by default', () => {
  check('PMT(0.25,2,90)', -62.5, 1e-12);
});
test('PMT allows a blank future balance for advance payments', () => {
  check('PMT(0.25,2,90,,1)', -50, 1e-12);
});
test('PMT takes end payments for an explicit balance', () => {
  check('PMT(0.25,2,90,0)', -62.5, 1e-12);
});
test('PMT uses end payments for an empty timing argument', () => {
  check('PMT(0.25,2,90,0,)', -62.5, 1e-12);
});
test('PMT preserves an earlier input error', () => {
  check('PMT(Inputs!I4,Inputs!I5,90)', '#N/A');
});
test('PMT uses the rate and term from separate cells', () => {
  check('PMT(Inputs!M2,Inputs!A2,90)', -62.5, 1e-12, { ref: 'A2', value: 1, after: -112.5 });
});
test('PMT reads an integer period count from text', () => {
  check('PMT(0.25,"2",90)', -62.5, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.256.
test('PPMT saves the first principal payment', () => {
  check('PPMT(Inputs!M2,1,2,90,0,0)', -40, 1e-12, { ref: 'M2', value: 0.5, after: -36 });
});
test('PPMT assumes full repayment by the end', () => {
  check('PPMT(0.25,2,2,90)', -50, 1e-12);
});
test('PPMT uses no terminal balance with the first advance payment', () => {
  check('PPMT(0.25,1,2,90,,1)', -50, 1e-12);
});
test('PPMT assumes end payments for the supplied future balance', () => {
  check('PPMT(0.25,1,2,90,0)', -40, 1e-12);
});
test('PPMT defaults an empty timing argument to end payments', () => {
  check('PPMT(0.25,1,2,90,0,)', -40, 1e-12);
});
test('PPMT keeps the first error from the period and balance', () => {
  check('PPMT(0.25,Inputs!I5,2,Inputs!I4)', '#VALUE!');
});
test('PPMT takes the payment number and length from cells', () => {
  check('PPMT(Inputs!M2,Inputs!A1,Inputs!A2,90)', -40, 1e-12, { ref: 'A1', value: 2, after: -50 });
});
test('PPMT converts the present balance from text', () => {
  check('PPMT(0.25,2,2,"90")', -50, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.263.
test('PV saves the balance from an annuity in advance', () => {
  check('PV(Inputs!M2,2,-50,0,1)', 90, 1e-12, { ref: 'M2', value: 1, after: 75 });
});
test('PV assumes a zero future value by default', () => {
  check('PV(0.25,2,-62.5)', 90, 1e-12);
});
test('PV uses a zero future value for a blank argument', () => {
  check('PV(0.25,2,-50,,1)', 90, 1e-12);
});
test('PV uses end payments with a final amount', () => {
  check('PV(0.25,2,-40,-10)', 64, 1e-12);
});
test('PV defaults empty timing to end payments', () => {
  check('PV(0.25,2,-40,-10,)', 64, 1e-12);
});
test('PV propagates the first of two errors', () => {
  check('PV(Inputs!I5,2,Inputs!I4)', '#VALUE!');
});
test('PV uses referenced term and discount rate', () => {
  check('PV(Inputs!M2,Inputs!A2,-62.5)', 90, 1e-12, { ref: 'A2', value: 1, after: 50 });
});
test('PV converts an integer payment from text', () => {
  check('PV(0.25,2,"-40",-10)', 64, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.270.
test('RATE solves a two period annuity before and after a balance edit', () => {
  check('RATE(2,0,-64,Inputs!D3,0,0)', 0.25, 1e-13, { ref: 'D3', value: 81, after: 0.125 });
});
test('RATE uses a zero terminal balance for two payments', () => {
  check('RATE(2,-62.5,90)', 0.25, 1e-13);
});
test('RATE solves an advance annuity with a blank terminal balance', () => {
  check('RATE(2,-50,90,,1,0)', 0.25, 1e-13);
});
test('RATE defaults to end payments for an explicit balance', () => {
  check('RATE(2,0,-81,64)', -1 / 9, 1e-13);
});
test('RATE uses end payments when only the guess follows', () => {
  check('RATE(2,0,-81,64,,0)', -1 / 9, 1e-13);
});
test('RATE finds a root above its default guess', () => {
  check('RATE(2,0,-4,9,0)', 0.5, 1e-13);
});
test('RATE uses the default guess with an empty last slot', () => {
  check('RATE(2,0,-4,9,0,)', 0.5, 1e-13);
});
test('RATE preserves a guess error', () => {
  check('RATE(2,0,-4,9,0,Inputs!I4)', '#N/A');
});
test('RATE refuses a flat nonzero annuity equation', () => {
  refuse('RATE(1,-10,0,20,0,0)', 'RATE');
});
test('RATE takes the period and two cash flows from cells', () => {
  check('RATE(Inputs!A2,0,Inputs!D1,Inputs!D3)', 0.25, 1e-13, { ref: 'D1', value: -100, after: 0 });
});
test('RATE reads a starting balance from text', () => {
  check('RATE(2,0,"-64",100)', 0.25, 1e-13);
});
test('RRI saves the annualized growth rate', () => {
  check('_xlfn.RRI(2,64,Inputs!D3)', 0.25, 1e-13, { ref: 'D3', value: 81, after: 0.125 });
});
test('RRI returns the period error before the amount errors', () => {
  check('_xlfn.RRI(Inputs!I5,Inputs!I4,100)', '#VALUE!');
});
test('RRI compounds between referenced balances', () => {
  check('_xlfn.RRI(Inputs!A3,Inputs!O2,Inputs!O5)', 1, 1e-13, { ref: 'O5', value: 8, after: 0 });
});
test('RRI accepts a period count from text', () => {
  check('_xlfn.RRI("3",8,64)', 1, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.293.
test('SLN deducts salvage before dividing by life', () => {
  check('SLN(Inputs!N5,100,6)', 150, 0, { ref: 'N5', value: 700, after: 100 });
});
test('SLN converts a numeric text life', () => {
  check('SLN(600,100,"5")', 100);
});
test('SLN returns the earlier cell error', () => {
  check('SLN(Inputs!I5,Inputs!I4,6)', '#VALUE!');
});
test('SLN takes cost and salvage from different rows', () => {
  check('SLN(Inputs!N4,Inputs!N1,Inputs!A4)', 100, 0, { ref: 'N1', value: 200, after: 75 });
});

// ECMA-376 Part 1, 18.17.7.314.
test('SYD uses a decreasing weight in the second period', () => {
  check('SYD(Inputs!N5,100,4,2)', 270, 0, { ref: 'N5', value: 700, after: 180 });
});
test('SYD ends with one part of ten', () => {
  check('SYD(Inputs!N5,100,4,4)', 90);
});
test('SYD returns the earlier error', () => {
  check('SYD(Inputs!I4,Inputs!I5,4,2)', '#N/A');
});
test('SYD accepts an integer life from text', () => {
  check('SYD(500,100,"4",1)', 160);
});

// ECMA-376 Part 1, 18.17.7.342.
test('VDB charges two whole periods with no switch', () => {
  check('VDB(Inputs!N1,10,4,0,2,2,TRUE)', 75, 1e-13, { ref: 'N1', value: 200, after: 150 });
});
test('VDB uses two as the declining balance factor', () => {
  check('VDB(100,10,4,0,1)', 50, 1e-13);
});
test('VDB uses the first period with the switch omitted', () => {
  check('VDB(100,10,4,0,1,2)', 50, 1e-13);
});
test('VDB uses the first period with an empty switch', () => {
  check('VDB(100,10,4,0,1,2,)', 50, 1e-13);
});
test('VDB rejects a negative salvage value', () => {
  check('VDB(100,-10,4,0,1,2,TRUE)', '#NUM!');
});
test('VDB leaves an empty factor unresolved', () => {
  refuse('VDB(100,10,4,0,1,,TRUE)', 'VDB');
});
test('VDB uses the first and last periods from cells', () => {
  check('VDB(Inputs!N1,10,4,Inputs!A1,Inputs!A2,2,TRUE)', 25, 1e-13, {
    ref: 'A2',
    value: 3,
    after: 37.5,
  });
});
test('VDB accepts a numeric no switch flag', () => {
  check('VDB(100,10,4,0,2,2,1)', 75, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.349.
test('XIRR finds the annual return from unordered later dates', () => {
  check('XIRR({-64;100;0},{42005;42735;42370},Inputs!M1)', 0.25, 1e-13);
});
test('XIRR solves the annual return with the default guess', () => {
  check('XIRR(Inputs!D1:D3,Inputs!E1:E3)', 0.25, 1e-13, { ref: 'D3', value: 81, after: 0.125 });
});
test('XIRR solves the annual return with an empty guess', () => {
  check('XIRR(Inputs!D1:D3,Inputs!E1:E3,)', 0.25, 1e-13);
});
test('XIRR combines two payments on one day after discarding times', () => {
  check('XIRR({-64;36;64},{42005.75;42735.5;42735.999},0.5)', 0.25, 1e-13);
});
test('XIRR keeps a direct error before reading dates', () => {
  check('XIRR(#N/A,#VALUE!)', '#N/A');
});
test('XIRR refuses an error within the values range', () => {
  refuse('XIRR(Inputs!I4,Inputs!I5)', 'XIRR');
});
test('XIRR refuses two annual roots', () => {
  refuse('XIRR({-1;5;-6},Inputs!E1:E3,0.25)', 'XIRR');
});
test('XIRR uses the integer guess from text', () => {
  check('XIRR({-5;6},{42005;42370},"0")', 0.2, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.350.
test('XNPV treats the first payment as immediate', () => {
  check('XNPV(Inputs!M2,Inputs!D1:D3,Inputs!E1:E3)', 0, 1e-13, {
    ref: 'D3',
    value: 125,
    after: 16,
  });
});
test('XNPV converts the discount rate from text', () => {
  check('XNPV("1",Inputs!D1:D3,Inputs!E1:E3)', -39, 1e-13);
});
test('XNPV combines same day payments after dropping time', () => {
  check('XNPV(0.25,{-64;25;50},{42005;42370.5;42370.25})', -4, 1e-13);
});
test('XNPV keeps the rate error before the schedule', () => {
  check('XNPV(Inputs!I5,Inputs!I4,Inputs!E1:E3)', '#VALUE!');
});
