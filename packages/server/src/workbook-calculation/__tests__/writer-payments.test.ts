/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, row, check as evaluate } from './writer-functions';
const input = [
  {
    name: 'Inputs',
    rows: row(1, [c('D1', -100), c('E1', 42005)]) + row(2, [c('D2', 110), c('E2', 42370)]),
  },
];
function check(formula: string, wanted: number, tolerance = 0) {
  evaluate(formula, wanted, input, tolerance);
}

// ECMA-376 Part 1, 18.17.7.72.
test('The CUMIPMT function uses the supplied cash flow terms', () => {
  check('CUMIPMT(0.1,1,1000,1,1,0)', -100, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.73.
test('The CUMPRINC function uses the supplied cash flow terms', () => {
  check('CUMPRINC(0.1,1,1000,1,1,0)', -1000, 1e-11);
});

// ECMA-376 Part 1, 18.17.7.80.
test('The DB function uses the supplied cash flow terms', () => {
  check('DB(1000,100,1,1)', 900, 1e-11);
});

// ECMA-376 Part 1, 18.17.7.83.
test('The DDB function uses the supplied cash flow terms', () => {
  check('DDB(1000,0,4,1)', 500);
});

// ECMA-376 Part 1, 18.17.7.95.
test('The DOLLARDE function uses the supplied cash flow terms', () => {
  check('DOLLARDE(1.2,8)', 1.25, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.96.
test('The DOLLARFR function uses the supplied cash flow terms', () => {
  check('DOLLARFR(1.25,8)', 1.2, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.106.
test('The EFFECT function uses the supplied cash flow terms', () => {
  check('EFFECT(0.1,1)', 0.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.129.
test('The FV function uses the supplied cash flow terms', () => {
  check('FV(0.1,1,0,-100)', 110, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.130.
test('The FVSCHEDULE function uses the supplied cash flow terms', () => {
  check('FVSCHEDULE(100,{0.01,0.02})', 103.02, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.172.
test('The IPMT function uses the supplied cash flow terms', () => {
  check('IPMT(0.1,1,1,100,0,0)', -10, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.173.
test('The IRR function uses the supplied cash flow terms', () => {
  check('IRR(Inputs!D1:D2)', 0.1, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.184.
test('The ISPMT function uses the supplied cash flow terms', () => {
  check('ISPMT(0.1,1,2,100)', -5, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.216.
test('The MIRR function uses the supplied cash flow terms', () => {
  check('MIRR(Inputs!D1:D2,0.1,0.1)', 0.1, 1e-13);
});

// ECMA-376 Part 1, 18.17.7.228.
test('The NOMINAL function uses the supplied cash flow terms', () => {
  check('NOMINAL(0.1,1)', 0.1, 1e-14);
});

// ECMA-376 Part 1, 18.17.7.235.
test('The NPER function uses the supplied cash flow terms', () => {
  check('NPER(0,-10,100)', 10, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.236.
test('The NPV function uses the supplied cash flow terms', () => {
  check('NPV(0.1,110)', 100, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.253.
test('The PMT function uses the supplied cash flow terms', () => {
  check('PMT(0.1,1,100)', -110, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.256.
test('The PPMT function uses the supplied cash flow terms', () => {
  check('PPMT(0.1,1,1,100)', -100, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.263.
test('The PV function uses the supplied cash flow terms', () => {
  check('PV(0.1,1,-110)', 100, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.270.
test('The RATE function uses the supplied cash flow terms', () => {
  check('RATE(1,0,-100,110)', 0.1, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.293.
test('The SLN function uses the supplied cash flow terms', () => {
  check('SLN(1000,100,9)', 100);
});

// ECMA-376 Part 1, 18.17.7.314.
test('The SYD function uses the supplied cash flow terms', () => {
  check('SYD(1000,100,2,1)', 600);
});

// ECMA-376 Part 1, 18.17.7.342.
test('The VDB function uses the supplied cash flow terms', () => {
  check('VDB(1000,0,4,0,1)', 500);
});

// ECMA-376 Part 1, 18.17.7.349.
test('The XIRR function uses the supplied cash flow terms', () => {
  check('XIRR(Inputs!D1:D2,Inputs!E1:E2)', 0.1, 1e-12);
});

// ECMA-376 Part 1, 18.17.7.350.
test('The XNPV function uses the supplied cash flow terms', () => {
  check('XNPV(0.1,Inputs!D1:D2,Inputs!E1:E2)', 0, 1e-12);
});

test('The PDURATION function uses the supplied cash flow terms', () => {
  check('_xlfn.PDURATION(0.5,8,27)', 3, 4e-15);
});

test('The RRI function uses the supplied cash flow terms', () => {
  check('_xlfn.RRI(3,8,27)', 0.5, 1e-15);
});
