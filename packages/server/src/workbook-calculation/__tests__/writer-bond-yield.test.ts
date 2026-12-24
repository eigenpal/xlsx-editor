/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './numerical-inputs';

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function uses the zero yield endpoint in the 1900 system', () => {
  check('PRICE(DATE(2006,1,1),DATE(2008,1,1),0.12,0,100,1,0)', 124, 0, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses the zero yield endpoint in the 1900 system', () => {
  check('YIELD(DATE(2006,1,1),DATE(2008,1,1),0.12,124,100,1,0)', 0, 0, undefined, false);
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function uses the zero yield endpoint in the 1900 system', () => {
  check(
    'ODDFPRICE(DATE(2006,4,1),DATE(2007,7,1),DATE(2006,1,1),DATE(2006,7,1),0.04,0,100,1,0)',
    105,
    0,
    undefined,
    false
  );
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function uses the zero yield endpoint in the 1900 system', () => {
  check(
    'ODDFYIELD(DATE(2006,4,1),DATE(2007,7,1),DATE(2006,1,1),DATE(2006,7,1),0.04,105,100,1,0)',
    0,
    0,
    undefined,
    false
  );
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function keeps a small positive return in the 1900 system', () => {
  const price = 123.99999;
  const wanted = (2 * (124 - price)) / (2 * price - 12 + Math.sqrt(144 + 448 * price));
  check(
    'YIELD(DATE(2006,1,1),DATE(2008,1,1),0.12,123.99999,100,1,0)',
    wanted,
    1e-14,
    undefined,
    false
  );
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function uses the zero yield endpoint in the 1904 system', () => {
  check('PRICE(DATE(2006,1,1),DATE(2008,1,1),0.12,0,100,1,0)', 124, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses the zero yield endpoint in the 1904 system', () => {
  check('YIELD(DATE(2006,1,1),DATE(2008,1,1),0.12,124,100,1,0)', 0, 0, undefined, true);
});

// ECMA-376 Part 1, 18.17.7.241.
test('The ODDFPRICE function uses the zero yield endpoint in the 1904 system', () => {
  check(
    'ODDFPRICE(DATE(2006,4,1),DATE(2007,7,1),DATE(2006,1,1),DATE(2006,7,1),0.04,0,100,1,0)',
    105,
    0,
    undefined,
    true
  );
});

// ECMA-376 Part 1, 18.17.7.242.
test('The ODDFYIELD function uses the zero yield endpoint in the 1904 system', () => {
  check(
    'ODDFYIELD(DATE(2006,4,1),DATE(2007,7,1),DATE(2006,1,1),DATE(2006,7,1),0.04,105,100,1,0)',
    0,
    0,
    undefined,
    true
  );
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function keeps a small positive return in the 1904 system', () => {
  const price = 123.99999;
  const wanted = (2 * (124 - price)) / (2 * price - 12 + Math.sqrt(144 + 448 * price));
  check(
    'YIELD(DATE(2006,1,1),DATE(2008,1,1),0.12,123.99999,100,1,0)',
    wanted,
    1e-14,
    undefined,
    true
  );
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function recovers a quarter from discounted annual flows', () => {
  check('YIELD(Inputs!L1,Inputs!L5,0.1,78.4,100,1,0)', 0.25, 2e-13);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses a small price over sixty periods', () => {
  check('YIELD(38718,49675,0,1.9684192301176E-49,100,2,0)', 12, 5e-13);
});

// ECMA-376 Part 1, 18.17.7.353.
test('The YIELD function uses a small price over four hundred eighty periods', () => {
  check('YIELD(38718,82547,0,2.196527427574077E-115,100,4,0)', 3, 2e-13);
});

// ECMA-376 Part 1, 18.17.7.257.
test('The PRICE function keeps a finite value after a large discount', () => {
  check('PRICE(DATE(2000,1,1),DATE(3024,1,1),0,1,100,1,0)', 100 * 2 ** -1024, 1e-319);
});

// ECMA-376 Part 1, 18.17.7.101.
test('The DURATION function uses the term of a single future payment', () => {
  check('DURATION(DATE(2000,1,1),DATE(3024,1,1),0,1,1,0)', 1024, 0);
});

// ECMA-376 Part 1, 18.17.7.208.
test('The MDURATION function divides the term by the interest factor', () => {
  check('MDURATION(DATE(2000,1,1),DATE(3024,1,1),0,1,1,0)', 512, 0);
});
