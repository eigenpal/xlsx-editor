/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check } from './regional-inputs';

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 01:00:00 on day 2958465', () => {
  check('TEXT(2958465+TIME(1,0,0),"hh:mm:ss")', '01:00:00', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 01:01:01 on day 2958465', () => {
  check('TEXT(2958465+TIME(1,1,1),"hh:mm:ss")', '01:01:01', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 09:35:05 on day 2958465', () => {
  check('TEXT(2958465+TIME(9,35,5),"hh:mm:ss")', '09:35:05', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 22:59:55 on day 2958465', () => {
  check('TEXT(2958465+TIME(22,59,55),"hh:mm:ss")', '22:59:55', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 23:59:59 on day 2958465', () => {
  check('TEXT(2958465+TIME(23,59,59),"hh:mm:ss")', '23:59:59', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the second at 2958465 plus 0.99999', () => {
  check('TEXT(2958465+0.99999,"hh:mm:ss")', '23:59:59', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the second at 2958465 plus 0.125', () => {
  check('TEXT(2958465+0.125,"hh:mm:ss")', '03:00:00', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function rounds to the next second at 2958465 plus 0.50001', () => {
  check('TEXT(2958465+0.50001,"hh:mm:ss")', '12:00:01', { date1904: false });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 01:00:00 on day 2957003', () => {
  check('TEXT(2957003+TIME(1,0,0),"hh:mm:ss")', '01:00:00', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 01:01:01 on day 2957003', () => {
  check('TEXT(2957003+TIME(1,1,1),"hh:mm:ss")', '01:01:01', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 09:35:05 on day 2957003', () => {
  check('TEXT(2957003+TIME(9,35,5),"hh:mm:ss")', '09:35:05', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 22:59:55 on day 2957003', () => {
  check('TEXT(2957003+TIME(22,59,55),"hh:mm:ss")', '22:59:55', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps 23:59:59 on day 2957003', () => {
  check('TEXT(2957003+TIME(23,59,59),"hh:mm:ss")', '23:59:59', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the second at 2957003 plus 0.99999', () => {
  check('TEXT(2957003+0.99999,"hh:mm:ss")', '23:59:59', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function keeps the second at 2957003 plus 0.125', () => {
  check('TEXT(2957003+0.125,"hh:mm:ss")', '03:00:00', { date1904: true });
});

// ECMA-376 Part 1, 18.17.7.322.
test('The TEXT function rounds to the next second at 2957003 plus 0.50001', () => {
  check('TEXT(2957003+0.50001,"hh:mm:ss")', '12:00:01', { date1904: true });
});
