/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, refuse } from './writer-functions';

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP returns a different sheet value for an exact negative key', () => {
  check('HLOOKUP(-2,Rates!A1:E3,3,FALSE)', 3);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP writes the selected text and preserves its formula', () => {
  check('HLOOKUP(4,Rates!A1:E3,2)', 'sz');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP writes a logical false result as a logical cache', () => {
  check('HLOOKUP(-8,Rates!A1:E4,4,FALSE)', false);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP writes an error from a result cell as an error cache', () => {
  check('HLOOKUP(6,Rates!A1:E4,4,FALSE)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP uses the first row as the result row', () => {
  check('HLOOKUP(-2,Rates!A1:E3,1,FALSE)', -2);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP selects the final key for a greater search value', () => {
  check('HLOOKUP(10,Rates!A1:E3,3,TRUE)', 11);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP uses the first duplicate after a case change', () => {
  check('HLOOKUP("TAG",Rates!A5:E6,2,FALSE)', 23);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP separates an absent result from the next populated column', () => {
  check('HLOOKUP(0,Rates!A1:E4,4,FALSE)', 0);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP treats a literal question mark as one character', () => {
  check('HLOOKUP("tAg~?",Rates!A5:E6,2,FALSE)', 17);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP recognizes an escaped star after a wildcard', () => {
  check('HLOOKUP("t*~*",Rates!A5:E6,2,FALSE)', 13);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP recognizes an escaped tilde with a leading wildcard', () => {
  check('HLOOKUP("?ag~~",Rates!A5:E6,2,FALSE)', 19);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP reads a row number from a numeric string', () => {
  check('HLOOKUP(6,Rates!A1:E3,"3",FALSE)', 7);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP uses a zero flag for an exact lookup', () => {
  check('HLOOKUP(5,Rates!A1:E3,3,0)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP preserves the type of a logical key', () => {
  check('HLOOKUP(TRUE,{1,TRUE;2,3},2,FALSE)', 3);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP reads a selected array value in a nested information test', () => {
  check('TYPE(HLOOKUP(2,{1,2;3,TRUE},2,FALSE))', 4);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP reads a row index from another worksheet', () => {
  check('HLOOKUP(0,Rates!A1:E3,Inputs!B4,FALSE)', 'sz');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP uses an area selected by INDEX', () => {
  check('HLOOKUP("tag",INDEX((Rates!A1:E2,Rates!A5:E6),,,2),2,FALSE)', 23);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP takes the preceding key with no fourth argument', () => {
  check('HLOOKUP(-3,Rates!A1:E3,3)', 2);
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP returns an error below all negative keys', () => {
  check('HLOOKUP(-9,Rates!A1:E3,2,TRUE)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP returns an error for an exact miss between keys', () => {
  check('HLOOKUP(-3,Rates!A1:E3,3,FALSE)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP returns a reference error when the requested row exceeds the table', () => {
  check('HLOOKUP(-2,Rates!A1:E3,4,TRUE)', error('#REF!'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP rejects a row below one before searching', () => {
  check('HLOOKUP(8,Rates!A1:E3,0,FALSE)', error('#VALUE!'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP propagates the first of two argument errors', () => {
  check('HLOOKUP(#NULL!,Rates!A1:E3,#NUM!,TRUE)', error('#NULL!'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP propagates a flag error from a different worksheet', () => {
  check('HLOOKUP(9,Rates!A1:E3,2,Inputs!D6)', error('#N/A'));
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP keeps an empty flag unresolved', () => {
  refuse('HLOOKUP(4,Rates!A1:E3,2,)', 'function-not-calculated');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP refuses an approximate search with adjacent duplicate keys', () => {
  refuse('HLOOKUP(4,{1,4,4;1,2,3},2,TRUE)', 'unsorted-lookup');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP refuses a mixed approximate key order', () => {
  refuse('HLOOKUP(4,{-2,"B",TRUE;1,2,3},2,TRUE)', 'unsorted-lookup');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP refuses a locale dependent approximate string', () => {
  refuse('HLOOKUP("é",{"a","b";1,2},2,TRUE)', 'text-locale');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP refuses a nonnumeric flag string', () => {
  refuse('HLOOKUP(0,Rates!A1:E3,2,"no")', 'text-conversion');
});

// ECMA-376 Part 1, 18.17.7.143.
test('HLOOKUP refuses a row number with two integer parts', () => {
  refuse('HLOOKUP(6,Rates!A1:E3,(0.7+0.1)*10-5,FALSE)', 'function-not-calculated');
});
