/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, refuse } from './writer-functions';

// Array arguments and scalar consumers follow ECMA-376 Part 1, 18.17.2.4, 18.17.2.7,
// 18.17.7.166 (INDEX), 18.17.7.217 (MMULT) and 18.17.7.306 (SUM).

test('The MUNIT function leaves a column unchanged under multiplication', () => {
  check('INDEX(MMULT(_xlfn.MUNIT(2),{5;8}),2,1)', 8);
});

test('The MUNIT function rejects a nonpositive size', () => {
  check('SUM(_xlfn.MUNIT(0))', error('#VALUE!'));
});

test('The MUNIT function sets every off diagonal position to zero', () => {
  check('INDEX(_xlfn.MUNIT(3),3,2)', 0);
});

test('The MUNIT function uses the integer part of its size', () => {
  check('SUM(_xlfn.MUNIT(2.8))', 2);
});

test('The TAKE function keeps every row when selecting the final column', () => {
  check('SUM(_xlfn.TAKE({1,2;3,4},,-1))', 6);
});

test('The DROP function keeps every row when dropping the first column', () => {
  check('SUM(_xlfn.DROP({1,2;3,4},,1))', 6);
});

test('The HSTACK function places a missing result beyond the short column', () => {
  check('INDEX(_xlfn.HSTACK({1;2},3),2,2)', error('#N/A'));
});

test('The VSTACK function places a missing result beyond the short row', () => {
  check('INDEX(_xlfn.VSTACK({1,2},3),2,2)', error('#N/A'));
});

test('The EXPAND function keeps the original width when the column count is omitted', () => {
  check('INDEX(_xlfn.EXPAND({1,2},3,,4),3,2)', 4);
});

test('The EXPAND function limits a padding error to the added cells', () => {
  check('INDEX(_xlfn.EXPAND({1,2},,3,1/0),1,3)', error('#DIV/0!'));
});

test('The SEQUENCE function defaults omitted columns and step to one', () => {
  check('SUM(_xlfn.SEQUENCE(3,,4))', 15);
});

test('The SEQUENCE function uses a fractional start and step', () => {
  check('INDEX(_xlfn.SEQUENCE(,4,0.125,0.25),1,4)', 0.875);
});

test('The TOCOL function defaults the ignore mask in column order', () => {
  check('INDEX(_xlfn.TOCOL({1,2;3,4},,TRUE),2,1)', 3);
});

test('The TOROW function defaults the ignore mask in column order', () => {
  check('INDEX(_xlfn.TOROW({1,2;3,4},,TRUE),1,2)', 3);
});

test('The WRAPROWS function keeps a short input on one row', () => {
  check('SUM(_xlfn.WRAPROWS({1,2,3},5))', 6);
});

test('The WRAPCOLS function pads a short final column', () => {
  check('INDEX(_xlfn.WRAPCOLS({1,2,3},2),2,2)', error('#N/A'));
});

test('The WRAPROWS function pads a short final row', () => {
  check('INDEX(_xlfn.WRAPROWS({1,2,3},2),2,2)', error('#N/A'));
});

test('The SORT function retains both stored prefixes', () => {
  check('INDEX(_xlfn._xlws.SORT({3;1;2}),2,1)', 2);
});

test('The FILTER function skips a fallback when a line matches', () => {
  check('SUM(_xlfn._xlws.FILTER({2;4;8},{0;1;1},1/0))', 12);
});

test('The MUNIT function preserves the imported cache outside an array consumer', () => {
  refuse('_xlfn.MUNIT(3)', 'function-not-calculated');
});

test('The SEQUENCE function preserves the imported cache outside an array consumer', () => {
  refuse('_xlfn.SEQUENCE(4)', 'function-not-calculated');
});

test('The FILTER function preserves the imported cache outside an array consumer', () => {
  refuse('_xlfn.FILTER({2;4},{1;0})', 'function-not-calculated');
});

test('The SORT function preserves the imported cache outside an array consumer', () => {
  refuse('_xlfn._xlws.SORT({3;2})', 'function-not-calculated');
});
