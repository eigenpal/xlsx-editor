/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { c, check, error, row } from './writer-functions';

const inputs = [
  {
    name: 'Inputs',
    rows:
      row(1, [c('A1', 1), c('B1', 2), c('C1', 4), c('D1', 'aa'), c('F1', 1)]) +
      row(2, [c('A2', 2), c('B2', 4), c('C2', 2), c('D2', 'ab'), c('F2', 0)]) +
      row(3, [c('A3', 3), c('B3', 6), c('C3', 1), c('D3', 'ba'), c('F3', 1)]) +
      row(4, [c('A4', 4), c('B4', 8), c('C4', 3), c('D4', 'bb'), c('F4', 0)]),
  },
];

test('The IFNA function leaves an unused fallback unread', () => {
  check('_xlfn.IFNA(4,MISSING(2))', 4, inputs);
});

test('The IFNA function preserves division by zero', () => {
  check('_xlfn.IFNA(1/0,77)', error('#DIV/0!'), inputs);
});

test('The IFS function skips false results and later tests', () => {
  check('_xlfn.IFS(FALSE,1/0,TRUE,5,TRUE,1/0)', 5, inputs);
});

test('The SWITCH function skips unused results and the default', () => {
  check('_xlfn.SWITCH(22,4,1/0,22,44,MISSING(1))', 44, inputs);
});

test('The SWITCH function returns the default after a miss', () => {
  check('_xlfn.SWITCH(2,7,10,99)', 99, inputs);
});

test('The IFNA function selects a fallback range for a sum', () => {
  check('SUM(_xlfn.IFNA(#N/A,Inputs!A1:A3))', 6, inputs);
});

test('The IFS function selects one range for a sum', () => {
  check('SUM(_xlfn.IFS(FALSE,Inputs!C1:C3,TRUE,Inputs!A1:A3))', 6, inputs);
});

test('The SWITCH function selects a matched range for a sum', () => {
  check('SUM(_xlfn.SWITCH(1,1,Inputs!B1:B2,2,Inputs!C1:C2))', 6, inputs);
});

test('The XOR function tests parity across a column', () => {
  check('_xlfn.XOR(Inputs!F1:F4)', false, inputs);
});

test('The XOR function takes the parity of numeric values', () => {
  check('_xlfn.XOR(1,0,1,1)', true, inputs);
});

test('The MAXIFS function combines two criteria', () => {
  check('_xlfn.MAXIFS(Inputs!B1:B4,Inputs!A1:A4,">1",Inputs!C1:C4,"<3")', 6, inputs);
});

test('The MINIFS function combines two criteria', () => {
  check('_xlfn.MINIFS(Inputs!B1:B4,Inputs!A1:A4,">1",Inputs!C1:C4,"<3")', 4, inputs);
});

test('The XMATCH function finds the next smaller key in an unordered column', () => {
  check('_xlfn.XMATCH(2.5,Inputs!C1:C4,-1,1)', 2, inputs);
});

test('The XMATCH function finds the next larger key in an unordered column', () => {
  check('_xlfn.XMATCH(2.5,Inputs!C1:C4,1,1)', 4, inputs);
});

test('The XMATCH function searches a pattern from the end', () => {
  check('_xlfn.XMATCH("a*",Inputs!D1:D4,2,-1)', 2, inputs);
});

test('The XMATCH function selects the last exact match', () => {
  check('_xlfn.XMATCH(0,Inputs!F1:F4,0,-1)', 4, inputs);
});

test('The XLOOKUP function reads the result of the next smaller key', () => {
  check('_xlfn.XLOOKUP(2.5,Inputs!C1:C4,Inputs!B1:B4,99,-1,1)', 4, inputs);
});

test('The XLOOKUP function reads the result of the next larger key', () => {
  check('_xlfn.XLOOKUP(2.5,Inputs!C1:C4,Inputs!B1:B4,99,1,1)', 8, inputs);
});

test('The XLOOKUP function returns the last wildcard match', () => {
  check('_xlfn.XLOOKUP("a*",Inputs!D1:D4,Inputs!B1:B4,99,2,-1)', 4, inputs);
});

test('The XLOOKUP function returns the last exact match', () => {
  check('_xlfn.XLOOKUP(0,Inputs!F1:F4,Inputs!B1:B4,99,0,-1)', 8, inputs);
});

test('The XLOOKUP function returns the fallback after a miss', () => {
  check('_xlfn.XLOOKUP(88,Inputs!A1:A4,Inputs!C1:C4,991)', 991, inputs);
});

test('The XMATCH function reports a missing position', () => {
  check('_xlfn.XMATCH(88,Inputs!A1:A4)', error('#N/A'), inputs);
});

test('The XLOOKUP function reports a miss without a fallback', () => {
  check('_xlfn.XLOOKUP(88,Inputs!A1:A4,Inputs!C1:C4)', error('#N/A'), inputs);
});

test('The IFNA function reads a blank fallback as zero', () => {
  check('_xlfn.IFNA(#N/A,Inputs!Z1)', 0, inputs);
});

test('The IFNA function reads a blank input as zero', () => {
  check('_xlfn.IFNA(Inputs!Z1,35)', 0, inputs);
});

test('The IFS function reads a blank result as zero', () => {
  check('_xlfn.IFS(TRUE,Inputs!Z1)', 0, inputs);
});

test('The IFS function reports no matching condition', () => {
  check('_xlfn.IFS(FALSE,1,FALSE,2)', error('#N/A'), inputs);
});

test('The SWITCH function reports a miss with no default', () => {
  check('_xlfn.SWITCH("abc","a*",5)', error('#N/A'), inputs);
});

test('The SWITCH function reads a blank result as zero', () => {
  check('_xlfn.SWITCH(1,1,Inputs!Z1)', 0, inputs);
});

test('The XOR function ignores text among logical values', () => {
  check('_xlfn.XOR({"a",TRUE})', true, inputs);
});

test('The XOR function requires a logical or numeric value', () => {
  check('_xlfn.XOR(Inputs!D1:D4)', error('#VALUE!'), inputs);
});

test('The MAXIFS function returns zero when no rows qualify', () => {
  check('_xlfn.MAXIFS(Inputs!A1:A4,Inputs!B1:B4,">100")', 0, inputs);
});

test('The MINIFS function returns zero when no rows qualify', () => {
  check('_xlfn.MINIFS(Inputs!A1:A4,Inputs!B1:B4,">100")', 0, inputs);
});

test('The MAXIFS function selects the only qualifying number', () => {
  check('_xlfn.MAXIFS(Inputs!A1:A4,Inputs!B1:B4,"<3")', 1, inputs);
});

test('The MINIFS function selects the first positive result', () => {
  check('_xlfn.MINIFS(Inputs!A1:A4,Inputs!B1:B4,">1")', 1, inputs);
});

test('The XMATCH function finds a position in ascending order', () => {
  check('_xlfn.XMATCH(6,Inputs!B1:B4,,2)', 3, inputs);
});

test('The XMATCH function finds a position in descending order', () => {
  check('_xlfn.XMATCH(4,{9,6,4,1},0,-2)', 3, inputs);
});

test('The XMATCH function finds a smaller key in descending order', () => {
  check('_xlfn.XMATCH(5,{9,6,4,1},-1,-2)', 3, inputs);
});

test('The XMATCH function finds a larger key in descending order', () => {
  check('_xlfn.XMATCH(5,{9,6,4,1},1,-2)', 2, inputs);
});

test('The XMATCH function reports a miss below the first key', () => {
  check('_xlfn.XMATCH(1,Inputs!B1:B4,-1,2)', error('#N/A'), inputs);
});

test('The XMATCH function matches digits in wildcard text', () => {
  check('_xlfn.XMATCH("a1*",{"Inputs!A2","a10"},2)', 2, inputs);
});

test('The XMATCH function treats a comparison sign as text', () => {
  check('_xlfn.XMATCH("<b",{"a","<B"},2)', 2, inputs);
});

test('The XLOOKUP function skips the fallback slot in ascending order', () => {
  check('_xlfn.XLOOKUP(5,Inputs!B1:B4,Inputs!C1:C4,,1,2)', 1, inputs);
});

test('The XLOOKUP function finds the last column in descending order', () => {
  check('_xlfn.XLOOKUP(1,{9,6,4,1},{8,7,2,5},,0,-2)', 5, inputs);
});

test('The XLOOKUP function selects a whole result row for a sum', () => {
  check('SUM(_xlfn.XLOOKUP(4,Inputs!B1:B4,Inputs!A1:C4,,,2))', 8, inputs);
});

test('The XLOOKUP function does not open the fallback on a binary hit', () => {
  check('_xlfn.XLOOKUP("Ab",Inputs!D1:D4,Inputs!A1:A4,1/0,0,2)', 2, inputs);
});

test('The XLOOKUP function takes the fallback beyond the last key', () => {
  check('_xlfn.XLOOKUP(9,Inputs!B1:B4,Inputs!C1:C4,41,1,2)', 41, inputs);
});

test('The XLOOKUP function treats an omitted fallback as missing', () => {
  check('_xlfn.XLOOKUP(0,Inputs!B1:B4,Inputs!C1:C4,,0,2)', error('#N/A'), inputs);
});
