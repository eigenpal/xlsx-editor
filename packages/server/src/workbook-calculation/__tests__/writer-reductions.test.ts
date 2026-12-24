/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Manual calculation, save and reopen of x:c, x:f and x:v.
// ECMA-376 Part 1, 18.3.1.4 (CT_Cell), 18.3.1.40 (CT_CellFormula) and 18.3.1.96 (ST_Xstring).
import { test } from 'bun:test';
import { check, error, refuse } from './writer-functions';
// ECMA-376 Part 1, 18.17.7.261.
test('PRODUCT(Inputs!B2:B5) returns 0', () => {
  check('PRODUCT(Inputs!B2:B5)', 0);
});
// ECMA-376 Part 1, 18.17.7.310.
test('SUMSQ(Inputs!B2:B5) returns 24', () => {
  check('SUMSQ(Inputs!B2:B5)', 24);
});
// ECMA-376 Part 1, 18.17.7.309.
test('SUMPRODUCT(Inputs!B2:B5,Inputs!C2:C5) returns 52', () => {
  check('SUMPRODUCT(Inputs!B2:B5,Inputs!C2:C5)', 52);
});
// ECMA-376 Part 1, 18.17.7.311.
test('SUMX2MY2(Inputs!B2:B5,Inputs!C2:C5) returns -252', () => {
  check('SUMX2MY2(Inputs!B2:B5,Inputs!C2:C5)', -252);
});
// ECMA-376 Part 1, 18.17.7.312.
test('SUMX2PY2(Inputs!B2:B5,Inputs!C2:C5) returns 300', () => {
  check('SUMX2PY2(Inputs!B2:B5,Inputs!C2:C5)', 300);
});
// ECMA-376 Part 1, 18.17.7.313.
test('SUMXMY2(Inputs!B2:B5,Inputs!C2:C5) returns 196', () => {
  check('SUMXMY2(Inputs!B2:B5,Inputs!C2:C5)', 196);
});
// ECMA-376 Part 1, 18.17.7.261.
test('PRODUCT(2^-600,2^-600,2^600,2^600) returns 1', () => {
  check('PRODUCT(2^-600,2^-600,2^600,2^600)', 1);
});
// ECMA-376 Part 1, 18.17.7.309.
test('SUMPRODUCT reports a product past the double range', () => {
  // SUM over a column of these two products gives the same error.
  check('SUMPRODUCT({1E200,-1E200},{1E200,1E200})', error('#NUM!'));
});
// ECMA-376 Part 1, 18.17.7.309.
test('SUMPRODUCT keeps a product inside the double range as PRODUCT does', () => {
  check('SUMPRODUCT({4E200},{4E200},{0},{1E-200})', 0);
  check('SUMPRODUCT({3},{0.1},{7})=PRODUCT(3,0.1,7)', true);
  check('SUMPRODUCT({1E200},{1E200},{1E-200},{1E-200})=PRODUCT(1E200,1E200,1E-200,1E-200)', true);
});
// ECMA-376 Part 1, 18.17.7.309.
test('SUMPRODUCT({1,2},{2;1}) returns error("#NUM!")', () => {
  check('SUMPRODUCT({1,2},{2;1})', error('#NUM!'));
});
// ECMA-376 Part 1, 18.17.7.311.
test('SUMX2MY2({134217729},{134217728}) returns 268435457', () => {
  check('SUMX2MY2({134217729},{134217728})', 268435457);
});
// ECMA-376 Part 1, 18.17.7.311.
test('SUMX2MY2({1E200},{1E200}) returns 0', () => {
  check('SUMX2MY2({1E200},{1E200})', 0);
});
// ECMA-376 Part 1, 18.17.7.312.
test('SUMX2PY2({1E200},{1E200}) returns error("#NUM!")', () => {
  check('SUMX2PY2({1E200},{1E200})', error('#NUM!'));
});
// ECMA-376 Part 1, 18.17.7.310.
test('SUMSQ keeps the smallest square that a double can hold', () => {
  check('SUMSQ(2^-537,2^-537)', 2 * Number.MIN_VALUE);
});
// ECMA-376 Part 1, 18.17.7.313.
test('SUMXMY2({1E200},{1E200}) returns 0', () => {
  check('SUMXMY2({1E200},{1E200})', 0);
});

// ECMA-376 Part 1, 18.17.7.261, 18.17.7.311 to 18.17.7.313. No subclause gives these results.
test('a reduction keeps the stored value when no evidence gives its result', () => {
  refuse('PRODUCT(Inputs!A2:A5)', 'function-not-calculated');
  for (const name of ['SUMX2MY2', 'SUMX2PY2', 'SUMXMY2'])
    refuse(name + '(Inputs!B2:B5,Inputs!C2:C4)', 'function-not-calculated');
});
